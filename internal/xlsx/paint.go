package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What a sheet's conditional formats paint: per cell the rules that hold and
// the look that wins, worked out by sheets' own calculator over the workbook as
// it stands. The rules are asked in their order; the first to set a property
// wins it, and one with stopIfTrue ends it for the cell. A rule that cannot be
// worked out for a cell is named as unknown there, with why: it is never
// guessed at, since its look would be taken for what a person sees.
//
// Cells are worked out as they are asked, and a rule's own reckoning (its
// average, its top ten) once: ask for a screenful, or tally whole columns.

const (
	paintEvals = 50_000                  // formulas worked out for one rule
	paintTime  = 1500 * time.Millisecond // and how long they may take, all rules together
	paintCells = 2_000_000               // cells a rule is tried on, one by one
)

// The properties rules compete for.
const (
	PaintFill = iota
	PaintColor
	PaintBold
	PaintItalic
	PaintUnder
	PaintStrike
	PaintFormat
	PaintLeft
	PaintRight
	PaintTop
	PaintBottom
	paintProps
)

// A CellPaint is what the rules give one cell.
type CellPaint struct {
	Look RuleLook // a colour scale's colour is its Fill
	// By is the rule each property comes from, by its place in
	// Painting.Rules; -1 for none.
	By   [paintProps]int
	Bar  *PaintedBar
	Icon *PaintedIcon
	// Unknown are the rules nobody can tell about here (see Painting.Why). One
	// that comes before the rule a property is from may win it.
	Unknown []int
}

// A PaintedBar is a data bar in a cell, from and to as shares of its width.
type PaintedBar struct {
	From, To float64
	Axis     float64 // where bars begin, when some go the other way; else 0
	Color    string
	Gradient bool
	BarOnly  bool
	Rule     int
}

// A PaintedIcon is an icon in a cell: which of its set, from 0 for the lowest.
type PaintedIcon struct {
	Set      string
	N        int
	IconOnly bool
	Rule     int
}

// A Painting works out what rules paint on a sheet. It is for one goroutine.
type Painting struct {
	Rules []Rule // those that touch the cells asked about, the first to win first

	wb      *grid.Workbook
	s       *grid.Sheet
	used    grid.Range
	work    []*ruleWork
	eng     *engine.Engine
	book    *paintBook
	rs      *resolver
	spent   time.Duration
	unknown int // how many rules were given up on
}

// ruleWork is what is known of a rule so far.
type ruleWork struct {
	at     [2]int // the cell its formulas are written for
	lines  *lineTest
	bounds []float64 // a cellIs rule's, where they are plain numbers
	memo   map[string]truth
	steady bool // its formula says the same wherever it reads the same cells
	evals  int
	said   string // why it could not be told for the last cell it could not

	read   bool
	nums   []float64
	seen   map[string]int // of duplicates: how often each value is there
	stops  []float64
	colors [][3]float64
}

// truth is whether a rule holds: no, yes, or unknown.
type truth int8

const (
	no truth = iota
	yes
	unsure
)

func truthOf(b bool) truth {
	if b {
		return yes
	}
	return no
}

// Paint works out what rules, as SheetRules gives them, paint on the cells of r
// (cells outside it may be asked about only if no other rule reaches them).
func Paint(wb *grid.Workbook, rules []Rule, sheet string, r grid.Range) *Painting {
	p := &Painting{wb: wb, s: (&gridBook{wb: wb}).sheet(sheet)}
	if p.s == nil {
		return p
	}
	p.used = p.s.Used()
	for _, ru := range rules {
		if !overlaps(ru.cells, []grid.Range{r}) {
			continue
		}
		w := &ruleWork{at: topLeft(ru.cells)}
		p.prepare(&ru, w)
		p.Rules, p.work = append(p.Rules, ru), append(p.work, w)
	}
	return p
}

// Tired tells that rules were given up on, or may soon be, for the time they
// take: another Painting begins afresh.
func (p *Painting) Tired() bool {
	return p.unknown > 0 || p.spent > paintTime*patience/4 || slices.ContainsFunc(p.work, func(w *ruleWork) bool { return w.evals > paintEvals/2 })
}

// Why says why a rule cannot be worked out, for all its cells or for some that
// were asked about; "" where it could.
func (p *Painting) Why(rule int) string { return cmp.Or(p.Rules[rule].why, p.work[rule].said) }

// unsure notes why a rule cannot be told for a cell.
func (w *ruleWork) unsure(why string) truth {
	w.said = why
	return unsure
}

// prepare reads off a rule what goes for all its cells.
func (p *Painting) prepare(ru *Rule, w *ruleWork) {
	if ru.why != "" {
		return
	}
	switch ru.Type {
	case "expression":
		if len(ru.Formulas) == 1 {
			w.lines = lineTestOf(ru.Formulas[0], w.at[0], w.at[1])
		}
	case "cellIs":
		n := 1
		if ru.Op == "between" || ru.Op == "notBetween" {
			n = 2
		}
		if len(ru.Formulas) < n || comparisons[ru.Op] == "" {
			ru.why = "it does not say what it compares with"
			return
		}
		ru.Formulas = ru.Formulas[:n]
		for _, f := range ru.Formulas {
			if v, err := strconv.ParseFloat(f, 64); err == nil {
				w.bounds = append(w.bounds, v)
			}
		}
		if len(w.bounds) < n {
			w.bounds = nil
		}
	case "containsText", "notContainsText", "beginsWith", "endsWith", "containsBlanks", "notContainsBlanks",
		"containsErrors", "notContainsErrors", "timePeriod":
	case "colorScale", "dataBar", "iconSet", "top10", "aboveAverage", "duplicateValues", "uniqueValues":
		return
	default:
		ru.why = "sheets does not know rules of its kind (" + ru.Type + ")"
		return
	}
	if w.lines != nil || w.bounds != nil {
		return
	}
	if len(ru.Formulas) == 0 || ru.Formulas[0] == "" {
		ru.why = "it holds no formula"
		return
	}
	w.steady, w.memo = true, map[string]truth{}
	for _, f := range ru.Formulas {
		d := formula.DepsOf(f)
		if len(d.Names)+len(d.Scoped)+len(d.Tables) > 0 || d.Volatile || hasFn(f, "ROW", "COLUMN", "ROWS", "COLUMNS", "CELL", "SHEET", "SUBTOTAL", "AGGREGATE") {
			w.steady = false
		}
		if hasFn(f, "RAND", "RANDBETWEEN", "RANDARRAY") {
			ru.why = "it is by chance"
		}
		for _, n := range d.Names {
			if ref, ok := p.wb.Defined(p.s.Name)(n); ok {
				for _, x := range formula.DepsOf(ref).Refs {
					if x.Sheet == "" {
						ru.why = "it uses the name " + n + ", which stands for other cells from each cell"
					}
				}
			}
		}
	}
}

// comparisons are the operators of cellIs rules, as formulas write them.
var comparisons = map[string]string{"lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">", "greaterThanOrEqual": ">=",
	"equal": "=", "notEqual": "<>", "between": "between", "notBetween": "notBetween"}

// At is what the rules give a cell.
func (p *Painting) At(row, col int) CellPaint {
	var on []int
	for i := range p.Rules {
		if inside(p.Rules[i].cells, row, col) {
			on = append(on, i)
		}
	}
	return p.at(row, col, on)
}

func inside(rs []grid.Range, row, col int) bool {
	return slices.ContainsFunc(rs, func(r grid.Range) bool { return r.Contains(row, col) })
}

var unpainted = func() (c CellPaint) {
	for i := range c.By {
		c.By[i] = -1
	}
	return
}()

// at asks the rules on, in their order.
func (p *Painting) at(row, col int, on []int) CellPaint {
	c := unpainted
	for _, i := range on {
		ru, w := &p.Rules[i], p.work[i]
		switch ru.Type {
		case "colorScale", "dataBar", "iconSet":
			if !p.scaled(&c, i, row, col) {
				c.Unknown = append(c.Unknown, i)
			}
			continue
		}
		switch p.holds(ru, w, row, col) {
		case unsure:
			c.Unknown = append(c.Unknown, i)
			continue
		case no:
			continue
		}
		c.lay(&ru.Look, i)
		if ru.Stop {
			break
		}
	}
	return c
}

// lay puts a rule's look under what the rules before it set.
func (c *CellPaint) lay(l *RuleLook, rule int) {
	win := func(prop int, sets bool) bool {
		if !sets || c.By[prop] >= 0 {
			return false
		}
		c.By[prop] = rule
		return true
	}
	if win(PaintFill, l.Fill != "") {
		c.Look.Fill, c.Look.Pattern = l.Fill, l.Pattern
	}
	if win(PaintColor, l.Color != "") {
		c.Look.Color = l.Color
	}
	if win(PaintBold, l.Bold != nil) {
		c.Look.Bold = l.Bold
	}
	if win(PaintItalic, l.Italic != nil) {
		c.Look.Italic = l.Italic
	}
	if win(PaintUnder, l.Under != nil) {
		c.Look.Under, c.Look.Line = l.Under, l.Line
	}
	if win(PaintStrike, l.Strike != nil) {
		c.Look.Strike = l.Strike
	}
	if win(PaintFormat, l.NumFmt != "") {
		c.Look.NumFmt = l.NumFmt
	}
	if len(l.Borders) == 0 {
		return
	}
	lines := map[string]RuleLine{}
	for side, x := range c.Look.Borders {
		lines[side] = x
	}
	for i, side := range [...]string{"left", "right", "top", "bottom"} {
		if x, ok := l.Borders[side]; win(PaintLeft+i, ok) {
			lines[side] = x
		}
	}
	c.Look.Borders = lines
}

// giveUp makes a rule unknown on all its cells.
func (p *Painting) giveUp(ru *Rule, why string) truth {
	if ru.why == "" {
		ru.why = why
		p.unknown++
	}
	return unsure
}

// holds tells whether a rule with a look holds for a cell.
func (p *Painting) holds(ru *Rule, w *ruleWork, row, col int) truth {
	if ru.why != "" {
		return unsure
	}
	if w.lines != nil {
		return truthOf(w.lines.holds(row, col))
	}
	switch ru.Type {
	case "top10", "aboveAverage", "duplicateValues", "uniqueValues":
		return p.ranked(ru, w, row, col)
	case "cellIs":
		return p.compared(ru, w, row, col)
	}
	return p.formula(ru, w, ru.Formulas[0], row, col)
}

// value is what a cell shows; false where nobody can tell.
func (p *Painting) value(row, col int) (*grid.Cell, bool) {
	c := p.wb.Value(p.s, row, col)
	if c == nil {
		return &grid.Cell{}, true
	}
	return c, !c.Pending
}

const (
	unknownCells = "it reads cells whose results are unknown"
	tooManyCells = "it is on more cells than sheets works out"
)

// compared is a rule on the cell's own value.
func (p *Painting) compared(ru *Rule, w *ruleWork, row, col int) truth {
	c, ok := p.value(row, col)
	if !ok {
		return w.unsure(unknownCells)
	}
	if c.Kind == grid.Error {
		return no
	}
	got, done := no, false
	if w.bounds != nil && (c.Kind == grid.Number || c.Kind == grid.Empty) {
		got, done = byNumbers(ru.Op, c.Num, w.bounds)
	}
	if !done {
		me := grid.CellName(w.at[0], w.at[1])
		texts := []string{me + comparisons[ru.Op] + "(" + ru.Formulas[0] + ")"}
		if len(ru.Formulas) == 2 {
			// Excel's dialog wants the lower first; a file may have them the
			// other way round, which counts only where both ways agree.
			a, b := "("+ru.Formulas[0]+")", "("+ru.Formulas[1]+")"
			texts = []string{"AND(" + me + ">=" + a + "," + me + "<=" + b + ")", "AND(" + me + ">=" + b + "," + me + "<=" + a + ")", a + "<=" + b}
		}
		var ts []truth
		for _, t := range texts {
			ts = append(ts, p.formula(ru, w, t, row, col))
		}
		got = ts[0]
		if len(ts) == 3 {
			if ts[2] != yes && ts[0] != ts[1] {
				got = w.unsure("its lower bound is above its upper one")
			}
			if ru.Op == "notBetween" && got != unsure {
				got = truthOf(got == no)
			}
		}
	}
	if c.Kind == grid.Empty && got == yes {
		// Not yet asked of Excel.
		return w.unsure("it would hold for an empty cell only if Excel takes it for 0 there")
	}
	return got
}

// byNumbers compares numbers; false where they are too near to tell apart from
// the last digits of a float, which the calculator does as Excel does.
func byNumbers(op string, x float64, to []float64) (truth, bool) {
	for _, b := range to {
		if x != b && math.Abs(x-b) <= 1e-12*math.Max(math.Abs(x), math.Abs(b)) {
			return no, false
		}
	}
	a := to[0]
	switch op {
	case "lessThan":
		return truthOf(x < a), true
	case "lessThanOrEqual":
		return truthOf(x <= a), true
	case "greaterThan":
		return truthOf(x > a), true
	case "greaterThanOrEqual":
		return truthOf(x >= a), true
	case "equal":
		return truthOf(x == a), true
	case "notEqual":
		return truthOf(x != a), true
	}
	if to[1] < a {
		return no, false
	}
	return truthOf((x >= a && x <= to[1]) == (op == "between")), true
}

// formula tells whether a formula, written for the rule's first cell, is true
// at a cell.
func (p *Painting) formula(ru *Rule, w *ruleWork, text string, row, col int) truth {
	if ru.why != "" {
		return unsure
	}
	f := formula.Shift(text, row-w.at[0], col-w.at[1])
	if w.steady {
		if t, ok := w.memo[f]; ok {
			return t
		}
	}
	if strings.Contains(f, "#REF!") && !strings.Contains(text, "#REF!") {
		return w.unsure("it reads past the edge of the sheet there")
	}
	if w.evals++; w.evals > paintEvals {
		return p.giveUp(ru, tooManyCells)
	}
	v, why := p.eval(f, row, col)
	t := no
	switch {
	case p.spent > paintTime*patience:
		return p.giveUp(ru, "it takes too long to work out here")
	case why != "":
		if w.evals == 1 && !strings.Contains(why, unknownCells) {
			return p.giveUp(ru, why) // it will not do better elsewhere
		}
		t = w.unsure(why)
	case v.Kind == engine.Bool:
		t = truthOf(v.Bool)
	case v.Kind == engine.Number:
		t = truthOf(v.Num != 0)
	}
	if w.steady {
		w.memo[f] = t
	}
	return t
}

// eval works out a formula as it reads in a cell. A rule's formula is an array
// formula, wherever it stands.
func (p *Painting) eval(f string, row, col int) (engine.Value, string) {
	if p.eng == nil {
		p.rs = wbResolver(p.wb)
		p.book = &paintBook{gridBook: &gridBook{wb: p.wb, text: func(sheet string, row, col int, f string) string {
			return p.rs.calcText(&formulaAt{sheet: sheet, row: row, col: col, text: f})
		}}, extents: map[string]grid.Range{}}
		p.eng = engine.New(p.book)
		p.eng.Date1904 = p.wb.Date1904
	}
	start := time.Now()
	defer func() { p.spent += time.Since(start) }()
	p.book.on, p.book.row, p.book.col = p.s, row, col
	v := p.eng.Eval(p.s.Name, row, col, p.rs.calcText(&formulaAt{sheet: p.s.Name, row: row, col: col, text: f}))
	if j := judgedOf(v); j.err != nil {
		if j.note == "" {
			j.note = "sheets cannot compute its formula"
		}
		return v, j.note
	}
	return v, ""
}

// paintBook is a workbook as a rule's formula reads it: every formula at the
// result it shows.
type paintBook struct {
	*gridBook
	on       *grid.Sheet
	row, col int
	extents  map[string]grid.Range
}

func (b *paintBook) Cell(sheet string, row, col int) (engine.Value, string) {
	s := b.of(sheet)
	if s == nil {
		return engine.Value{}, ""
	}
	c := b.wb.Value(s, row, col)
	if c == nil {
		return engine.Value{}, ""
	}
	if c.Pending {
		return engine.Unknown(unknownCells), ""
	}
	return cellToCalc(*c), ""
}

func (b *paintBook) of(sheet string) *grid.Sheet {
	if b.on != nil && b.on.Name == sheet {
		return b.on
	}
	return b.sheet(sheet)
}

func (b *paintBook) KeptFormula(sheet string, row, col int) string {
	if s := b.of(sheet); s != nil {
		if c := s.At(row, col); c != nil {
			return c.Formula
		}
	}
	return ""
}

func (b *paintBook) Extent(sheet string) (int, int, bool) {
	s := b.of(sheet)
	if s == nil {
		return 0, 0, false
	}
	u := b.used(s)
	return max(u.R2, 0), max(u.C2, 0), true
}

func (b *paintBook) Start(sheet string) (int, int) {
	s := b.of(sheet)
	if s == nil {
		return 1, 1
	}
	u := b.used(s)
	return u.R1, u.C1
}

func (b *paintBook) used(s *grid.Sheet) grid.Range {
	u, ok := b.extents[s.Name]
	if !ok {
		u = s.Used()
		b.extents[s.Name] = u
	}
	return u
}

func (b *paintBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	if row == b.row && col == b.col && b.of(sheet) == b.on {
		return row, col, engine.Area{R1: row, C1: col, R2: row, C2: col}, true
	}
	return 0, 0, engine.Area{}, false
}

func (b *paintBook) arraysIn(string) []grid.Range { return nil }

// gather reads the values of a rule that goes by all its cells.
func (p *Painting) gather(ru *Rule, w *ruleWork) {
	w.read = true
	each := ru.Type == "duplicateValues" || ru.Type == "uniqueValues"
	if each {
		w.seen = map[string]int{}
	}
	for i, r := range ru.cells {
		for _, part := range without(r.Intersect(p.used), ru.cells[:i], true) { // a cell named twice counts once
			p.s.Each(part, func(row, col int, _ *grid.Cell) {
				if ru.why != "" {
					return
				}
				c, ok := p.value(row, col)
				switch {
				case !ok:
					p.giveUp(ru, unknownCells)
				case each:
					for _, k := range sameAs(c) {
						w.seen[k]++
					}
				case c.Kind == grid.Error:
					p.giveUp(ru, "a cell it goes by shows an error")
				case c.Kind == grid.Number:
					w.nums = append(w.nums, c.Num)
				}
			})
		}
	}
	slices.Sort(w.nums)
}

// sameAs are the ways a value may be taken for another's: exactly, and as
// COUNTIF would.
func sameAs(c *grid.Cell) []string {
	switch c.Kind {
	case grid.Number:
		return []string{"=" + strconv.FormatFloat(c.Num, 'g', -1, 64), "~" + strconv.FormatFloat(c.Num, 'g', 15, 64)}
	case grid.Text:
		t := strings.ToLower(c.Text)
		if x, err := strconv.ParseFloat(strings.TrimSpace(t), 64); err == nil {
			return []string{"=t" + t, "~" + strconv.FormatFloat(x, 'g', 15, 64)}
		}
		return []string{"=t" + t, "~t" + strings.TrimSpace(t)}
	case grid.Bool:
		return []string{fmt.Sprintf("=%t", c.Bool), fmt.Sprintf("~t%t", c.Bool)}
	}
	return nil
}

// ranked is a rule that sets a cell against the others: top ten, average,
// duplicates.
func (p *Painting) ranked(ru *Rule, w *ruleWork, row, col int) truth {
	if !w.read {
		p.gather(ru, w)
	}
	if ru.why != "" {
		return unsure
	}
	c, ok := p.value(row, col)
	if !ok {
		return w.unsure(unknownCells)
	}
	if w.seen != nil {
		keys := sameAs(c)
		switch {
		case c.Kind == grid.Empty && c.Formula == "":
			return no
		case keys == nil || c.Kind == grid.Text && (c.Text == "" || strings.ContainsAny(c.Text, "*?~") || len(c.Text) > 255):
			return w.unsure("what is alike is not clear: an error, an empty text or one with * or ?")
		case (w.seen[keys[0]] > 1) != (w.seen[keys[1]] > 1):
			return w.unsure("what is alike is not clear: the number 1 and the text 1, say")
		}
		return truthOf((w.seen[keys[0]] > 1) == (ru.Type == "duplicateValues"))
	}
	if c.Kind != grid.Number || len(w.nums) == 0 {
		return no
	}
	if ru.Type == "aboveAverage" {
		sum := 0.0
		for _, x := range w.nums {
			sum += x
		}
		mean := sum / float64(len(w.nums))
		if w.nums[0] == w.nums[len(w.nums)-1] {
			mean = w.nums[0]
		} else if math.Abs(c.Num-mean) <= 1e-12*math.Abs(mean) && c.Num != mean {
			return w.unsure("a value is too near the average to tell")
		}
		return truthOf(ru.OrEqual && c.Num == mean || (c.Num > mean) != ru.Below && c.Num != mean)
	}
	n := ru.Rank
	if n == 0 {
		n = 10
	}
	if ru.Percent {
		n = max(1, len(w.nums)*n/100)
	}
	n = min(n, len(w.nums))
	if ru.Bottom {
		return truthOf(c.Num <= w.nums[n-1])
	}
	return truthOf(c.Num >= w.nums[len(w.nums)-n])
}

// stop is where a stop of a scale, a bar or an icon set lies.
func (p *Painting) stop(ru *Rule, w *ruleWork, s Stop) float64 {
	lo, hi := w.nums[0], w.nums[len(w.nums)-1]
	switch s.Type {
	case "min":
		return lo
	case "max":
		return hi
	case "autoMin":
		return min(0, lo)
	case "autoMax":
		return max(0, hi)
	}
	x, err := strconv.ParseFloat(s.Val, 64)
	if err != nil {
		v, why := p.eval(formula.FromFile(strings.TrimPrefix(s.Val, "=")), w.at[0], w.at[1])
		if why == "" && v.Kind != engine.Number {
			why = "where it begins is not a number"
		}
		if why != "" {
			p.giveUp(ru, why)
			return 0
		}
		x = v.Num
	}
	switch s.Type {
	case "percent":
		return lo + (hi-lo)*x/100
	case "percentile":
		at := x / 100 * float64(len(w.nums)-1)
		if at < 0 || at > float64(len(w.nums)-1) {
			p.giveUp(ru, "it goes by a percentile there is not")
			return 0
		}
		i := int(at)
		return w.nums[i] + (w.nums[min(i+1, len(w.nums)-1)]-w.nums[i])*(at-float64(i))
	}
	return x
}

// scaled lays a colour scale, a data bar or an icon; false where it cannot be
// told.
func (p *Painting) scaled(c *CellPaint, rule, row, col int) bool {
	ru, w := &p.Rules[rule], p.work[rule]
	if ru.why == "" && !w.read {
		p.gather(ru, w)
		p.place(ru, w)
	}
	if ru.why != "" {
		return false
	}
	v, ok := p.value(row, col)
	if !ok {
		w.unsure(unknownCells)
		return false
	}
	if v.Kind != grid.Number {
		return true
	}
	x := v.Num
	switch {
	case ru.Icons != nil:
		if c.Icon != nil {
			return true
		}
		n := 0
		for i, s := range ru.Icons.At {
			if i > 0 && (x > w.stops[i] || x == w.stops[i] && !s.Above) {
				n = i
			}
		}
		if ru.Icons.Reverse {
			n = len(w.stops) - 1 - n
		}
		c.Icon = &PaintedIcon{Set: ru.Icons.Set, N: n, IconOnly: ru.Icons.IconOnly, Rule: rule}
	case ru.Bar != nil:
		if c.Bar != nil {
			return true
		}
		c.Bar = ru.Bar.at(x, w.stops[0], w.stops[1])
		c.Bar.Rule = rule
	case c.By[PaintFill] < 0:
		i := 0
		for i < len(w.stops)-2 && x > w.stops[i+1] {
			i++
		}
		share := max(0, min(1, (x-w.stops[i])/(w.stops[i+1]-w.stops[i])))
		hex := "" // to within one step of what Excel mixes
		for k := range 3 {
			hex += fmt.Sprintf("%02X", int(math.Round(w.colors[i][k]+(w.colors[i+1][k]-w.colors[i][k])*share)))
		}
		c.Look.Fill, c.By[PaintFill] = hex, rule
	}
	return true
}

// place works out where a rule's stops lie.
func (p *Painting) place(ru *Rule, w *ruleWork) {
	if ru.why != "" || len(w.nums) == 0 {
		return // no number to paint
	}
	stops := ru.Scale
	if ru.Bar != nil {
		stops = []Stop{ru.Bar.Low, ru.Bar.High}
	} else if ru.Icons != nil {
		stops = ru.Icons.At
	}
	for i, s := range stops {
		w.stops = append(w.stops, p.stop(ru, w, s))
		if ru.why == "" && i > 0 && (w.stops[i] < w.stops[i-1] || w.stops[i] == w.stops[i-1] && ru.Icons == nil) {
			p.giveUp(ru, "its steps are not in order, or its numbers all the same")
		}
		if s.Color != "" {
			v, _ := strconv.ParseUint(s.Color, 16, 32)
			w.colors = append(w.colors, [3]float64{float64(v >> 16), float64(v >> 8 & 255), float64(v & 255)})
		}
	}
}

// at is the bar of a value, from lo to hi.
func (b *Bar) at(x, lo, hi float64) *PaintedBar {
	x = max(lo, min(hi, x))
	out := &PaintedBar{Color: b.Color, Gradient: b.Gradient, BarOnly: b.BarOnly}
	if b.axis && lo < 0 {
		out.Axis = min(1, -lo/(hi-lo))
		end := (x - lo) / (hi - lo)
		out.From, out.To = min(out.Axis, end), max(out.Axis, end)
		if x < 0 {
			out.Color = b.Negative
		}
		return out
	}
	out.To = b.MinLen + (x-lo)/(hi-lo)*(b.MaxLen-b.MinLen)
	return out
}

// A tally is how many cells a painting gives a key, and one of them.
type tally struct {
	n    int
	cell CellPaint
}

// tally counts the cells of r by what key makes of them, going by the rules of
// accepts (and those that stop them). Rules that go by the line alone cost the
// same for whole columns as for a few rows.
func (p *Painting) tally(r grid.Range, of func(*Rule) bool, key func(*CellPaint) string) map[string]*tally {
	var on []int
	for i := range p.Rules {
		if ru := &p.Rules[i]; (of(ru) || ru.Stop) && overlaps(ru.cells, []grid.Range{r}) {
			on = append(on, i)
		}
	}
	for { // again when a rule was given up on underway: its cells are unknown, all of them
		before := p.unknown
		out := p.count(r, on, key)
		if p.unknown == before {
			return out
		}
	}
}

func (p *Painting) count(r grid.Range, on []int, key func(*CellPaint) string) map[string]*tally {
	out := map[string]*tally{}
	add := func(c CellPaint, n int) {
		k := key(&c)
		t := out[k]
		if t == nil {
			t = &tally{cell: c}
			out[k] = t
		}
		t.n += n
	}
	// Where the rules' ranges begin and end cut r into blocks, over each of
	// which the same rules stand.
	rows, cols, parts := []int{r.R1}, []int{r.C1}, 0
	for _, i := range on {
		for _, x := range p.Rules[i].cells {
			if x = x.Intersect(r); !x.Empty() {
				rows, cols, parts = append(rows, x.R1, x.R2+1), append(cols, x.C1, x.C2+1), parts+1
			}
		}
	}
	tidy := func(at []int, end int) []int {
		slices.Sort(at)
		at = slices.Compact(at)
		if at[len(at)-1] != end+1 {
			at = append(at, end+1)
		}
		return at
	}
	rows, cols = tidy(rows, r.R2), tidy(cols, r.C2)
	if len(rows)*len(cols)*max(parts, 1) > 20_000_000 {
		for _, i := range on {
			p.giveUp(&p.Rules[i], "it is on too many separate ranges")
		}
		rows, cols = []int{r.R1, r.R2 + 1}, []int{r.C1, r.C2 + 1}
	}
	for a := 0; a+1 < len(rows); a++ {
		for b := 0; b+1 < len(cols); b++ {
			at := grid.Range{R1: rows[a], C1: cols[b], R2: rows[a+1] - 1, C2: cols[b+1] - 1}
			var here []int
			every, across := 1, 1
			for _, i := range on {
				ru := &p.Rules[i]
				if !inside(ru.cells, at.R1, at.C1) && !(ru.why != "" && overlaps(ru.cells, []grid.Range{at})) {
					continue
				}
				here = append(here, i)
				switch t := p.work[i].lines; {
				case ru.why != "": // the same everywhere: unknown
				case t != nil && every > 0:
					n, m := t.period()
					every, across = lcm(every, n), lcm(across, m)
				default:
					every = 0
				}
			}
			if every == 0 || every*across > 100_000 {
				if at.Rows()*at.Cols() > paintCells {
					for _, i := range here {
						if p.work[i].lines == nil {
							p.giveUp(&p.Rules[i], tooManyCells)
						}
					}
					return out
				}
				every, across = at.Rows(), at.Cols()
			}
			for i := 0; i < min(every, at.Rows()); i++ {
				for j := 0; j < min(across, at.Cols()); j++ {
					n := ((at.Rows()-i-1)/every + 1) * ((at.Cols()-j-1)/across + 1)
					add(p.at(at.R1+i, at.C1+j, here), n)
				}
			}
		}
	}
	return out
}

func lcm(a, b int) int {
	x, y := a, b
	for y != 0 {
		x, y = y, x%y
	}
	return a / x * b
}
