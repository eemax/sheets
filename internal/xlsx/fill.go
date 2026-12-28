package xlsx

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/series"
)

// FillOptions say how far a series goes, and how.
type FillOptions struct {
	Count int          // how many cells in all, the ones it starts from among them
	Until *input.Value // or the value it stops at
	Right bool         // along the row; otherwise down
	Step  series.Step
}

// FillLine is what one column (or row, filled right) of a fill came to.
type FillLine struct {
	At     string   `json:"at"`     // its cells
	Shown  []string `json:"shown"`  // the first values and the last, as the cells show them
	Copied bool     `json:"copied"` // nothing in it goes on: Excel, too, only copies it
	what   string
}

type FillResult struct {
	RangeResult
	Lines []FillLine `json:"series"`
}

// Fill continues the cells of start as Excel's fill handle does: values go on
// as the series they begin, what begins none is copied, formulas shift, and
// every cell has the look, link, validation and rules of the one it goes on
// from, but not its note. An Excel table filled past its end takes the cells in.
func (e *Editor) Fill(sheet string, start grid.Range, o FillOptions) (FillResult, error) {
	var res FillResult
	if err := e.asSaved(); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	if start.OpenDown() || start.OpenRight() {
		return res, fmt.Errorf("%s is whole %s: give the cells the series starts from", start, map[bool]string{true: "columns", false: "rows"}[start.OpenDown()])
	}
	// A fill goes along cells i of lines k: rows of columns, or columns of rows.
	along, lines := start.Rows(), start.Cols()
	if o.Right {
		along, lines = lines, along
	}
	at := func(k, i int) (row, col int) {
		if o.Right {
			return start.R1 + k, start.C1 + i
		}
		return start.R1 + i, start.C1 + k
	}
	runs, err := e.seriesOf(sheet, along, lines, at, o)
	if err != nil {
		return res, err
	}
	n := o.Count
	if o.Until != nil {
		if n, err = until(runs, along, *o.Until, e.wb.Date1904); err != nil {
			return res, err
		}
	}
	all := start
	if o.Right {
		all.C2 = start.C1 + n - 1
	} else {
		all.R2 = start.R1 + n - 1
	}
	res.From, res.To = grid.FormatRef(sheet, start), grid.FormatRef(sheet, all)
	switch {
	case n < along:
		return res, fmt.Errorf("the series starts from %d cells (%s), so --count is more than that: it counts them in", along, start)
	case n == along && o.Until != nil:
		return res, fmt.Errorf("nothing to fill: the next value is past %s", shownInput(*o.Until))
	case n == along:
		return res, fmt.Errorf("%s has no empty cell to fill: give how many cells the series has in all (--count 12), or where it stops (--until)", start)
	case all.R2 > grid.MaxRows || all.C2 > grid.MaxCols:
		return res, fmt.Errorf("%s from %s run off the sheet", countOf(n, "cell"), start)
	}
	// Every value first: a series that leaves Excel's dates changes nothing.
	type value struct {
		k, i int
		v    series.Value
	}
	var values []value
	lay := e.layouts[sheet]
	check := lay != nil && (lay.extra || lay.valueMeta)
	checked := map[[2]int]bool{}
	for k, r := range runs {
		if r.s.Copied {
			continue
		}
		for i := along; i < n; i++ {
			v, err := r.s.At(i)
			if err != nil {
				return res, err
			}
			if !v.Copy {
				row, col := at(k, i%along)
				if key := [2]int{row, col}; check && !checked[key] {
					if err := e.checkRewrite(sheet, row, col, "continue the series from"); err != nil {
						return res, err
					}
					checked[key] = true
				}
				values = append(values, value{k, i, v})
			}
		}
	}
	rest := all
	if o.Right {
		rest.C1 = start.C2 + 1
	} else {
		rest.R1 = start.R2 + 1
	}
	if err := e.checkPivot(sheet, rest); err != nil {
		return res, err
	}
	if err := e.checkLinkSpans(sheet, all); err != nil {
		return res, err
	}
	if check && o.Right {
		for _, t := range e.tablesOn(sheet) {
			if t.headers > 0 && start.Contains(t.ref.R1, start.C1) && !start.Intersect(t.ref).Empty() && start.C2 <= t.ref.C2 {
				for col := start.C1; col <= start.C2; col++ {
					if err := e.checkRewrite(sheet, t.ref.R1, col, "fill from"); err != nil {
						return res, err
					}
				}
			}
		}
	}
	over := e.heldIn(sheet, rest)
	e.give(sheet, rest)
	if err := e.checkTotals(sheet, rest); err != nil {
		return res, err
	}
	grown, header, err := e.growFilled(sheet, start, all, o.Right)
	if err != nil {
		return res, err
	}
	if err := e.fillCopies(sheet, start, rest, o.Right, header); err != nil {
		return res, err
	}
	e.joinFilledConds(sheet, start, rest)
	for _, x := range values {
		row, col := at(x.k, x.i)
		v := input.Value{Kind: grid.Number, Num: x.v.Num}
		if x.v.Kind == series.Text {
			v = input.Value{Kind: grid.Text, Text: x.v.Text}
		}
		if row == header {
			continue
		}
		e.filling = true // the cell has its look, and keeps it
		err := e.Set(sheet, row, col, v)
		if e.filling = false; err != nil {
			return res, err
		}
	}
	if header > 0 {
		if err := e.fillHeader(sheet, header, start, rest, runs[header-start.R1].s); err != nil {
			return res, err
		}
	}
	for k, r := range runs {
		r1, c1 := at(k, 0)
		r2, c2 := at(k, n-1)
		l := FillLine{At: grid.Range{R1: r1, C1: c1, R2: r2, C2: c2}.String(), Copied: r.s.Copied, what: r.what}
		if r.what == "formulas" {
			l.Shown = nil
		} else {
			for i := range n {
				if i >= max(3, along+1) && i < n-1 {
					continue
				}
				v, err := r.s.At(i)
				if err != nil {
					return res, err
				}
				l.Shown = append(l.Shown, r.shown(v, e.wb.Date1904))
			}
		}
		res.Lines = append(res.Lines, l)
	}
	res.Cells = rest.Rows() * rest.Cols()
	res.Notes = append(res.Notes, runNotes(runs, o)...)
	if grown != "" {
		res.Notes = append(res.Notes, grown)
	}
	if over > 0 {
		res.Notes = append(res.Notes, fmt.Sprintf("%s that held something %s written over", countOf(over, "cell"), map[bool]string{true: "was", false: "were"}[over == 1]))
	}
	return res, nil
}

// fillRun is a line to fill: its series, and how its cells write numbers.
type fillRun struct {
	at    string // its first cell
	seeds []grid.Cell
	codes []string
	s     *series.Series
	what  string // "formulas", "dates", "" or what is only copied
	byDay bool   // dates that show no day, going on by days
	// ends is the month end after a date that is one, and goes on by its day.
	ends string
}

func (r fillRun) shown(v series.Value, d1904 bool) string {
	c := r.seeds[v.From]
	switch {
	case !v.Copy && v.Kind == series.Text:
		return v.Text
	case !v.Copy:
		return strings.TrimSpace(engine.FormatNumber(v.Num, r.codes[v.From], d1904))
	case c.Formula != "":
		return "="
	case c.Kind == grid.Number:
		return strings.TrimSpace(engine.FormatNumber(c.Num, r.codes[v.From], d1904))
	case c.Kind == grid.Bool:
		return strings.ToUpper(strconv.FormatBool(c.Bool))
	}
	return c.Text
}

// seriesOf reads the cells a fill starts from and finds how each line goes on.
func (e *Editor) seriesOf(sheet string, along, lines int, at func(k, i int) (int, int), o FillOptions) ([]fillRun, error) {
	s := e.wb.Sheet(sheet)
	var out []fillRun
	var all [][]series.Seed
	var stepErr error
	stepped, some := false, false
	for k := range lines {
		var r fillRun
		var seeds []series.Seed
		formulas, dates, noDay := 0, 0, 0
		for i := range along {
			row, col := at(k, i)
			c := s.Get(row, col)
			code := "General"
			if int(c.Fmt) < len(e.wb.Formats) && e.wb.Formats[c.Fmt].Code != "" {
				code = e.wb.Formats[c.Fmt].Code
			}
			r.seeds, r.codes = append(r.seeds, c), append(r.codes, code)
			some = some || !c.IsEmpty()
			seed := series.Seed{}
			switch {
			case c.Pending && c.Formula == "":
				return nil, fmt.Errorf("the file holds something in %s that is no value (it reads as ?): write a value there first", grid.CellName(row, col))
			case c.Formula != "":
				seed.Kind = series.Formula
				formulas++
			case c.Kind == grid.Text:
				seed = series.Seed{Kind: series.Text, Text: c.Text}
			case c.Kind == grid.Number:
				seed = series.Seed{Kind: series.Number, Num: c.Num}
				if int(c.Fmt) < len(e.wb.Formats) && e.wb.Formats[c.Fmt].Kind.IsTemporal() {
					p := engine.DatePartsOf(c.Num, code)
					seed.Kind = series.Date
					if clock := p.Hour || p.Minute || p.Second; clock && !p.Year && !p.Month && !p.Day {
						seed.Kind = series.Clock
					} else if dates++; !p.Day && !clock && (p.Month || p.Year) {
						noDay++
					}
					seed.Months = strings.EqualFold(code, "mmm-yy")
				}
			}
			seeds = append(seeds, seed)
		}
		row, col := at(k, 0)
		r.at = grid.CellName(row, col)
		all = append(all, seeds)
		r.byDay = noDay == 1 && len(seeds) == 1 && !seeds[0].Months && o.Step.Unit == ""
		if o.Step.Unit == "month" && len(seeds) == 1 && dates == 1 {
			r.ends, _ = series.ShortEnd(seeds[0].Num, int(o.Step.N), e.wb.Date1904)
		}
		if formulas == len(seeds) {
			r.what = "formulas"
		} else if dates == len(seeds) {
			r.what = "dates"
		}
		out = append(out, r)
	}
	for k := range out {
		r, seeds := &out[k], all[k]
		beside := slices.Concat(append(slices.Clone(all[:k]), all[k+1:]...)...)
		var err error
		if o.Step != (series.Step{}) {
			if r.s, err = series.New(seeds, beside, o.Step, e.wb.Date1904); err == nil {
				stepped = true
			} else if stepErr == nil {
				stepErr = fmt.Errorf("%s: %w", r.at, err)
			}
			if err != nil && along > 1 {
				return nil, err
			}
		}
		if r.s == nil {
			if r.s, err = series.New(seeds, beside, series.Step{}, e.wb.Date1904); err != nil {
				return nil, err
			}
		}
		if r.s.Copied && r.what != "formulas" {
			r.what = "copied"
		}
	}
	if !some {
		row, col := at(0, 0)
		return nil, fmt.Errorf("%s is empty: a series starts from a value: sheets fill <file> %s 1 --count 12", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), cliRange(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}))
	}
	if stepErr != nil && !stepped {
		return nil, stepErr
	}
	return out, nil
}

// runNotes says what a person would not expect of the lines filled.
func runNotes(runs []fillRun, o FillOptions) []string {
	var notes, numbers, texts []string
	for _, r := range runs {
		held := slices.ContainsFunc(r.seeds, func(c grid.Cell) bool { return !c.IsEmpty() })
		if r.byDay && r.what == "dates" {
			notes = append(notes, r.at+" goes on by days, as in Excel, though its format shows none: --step month (or year) for the next one")
		}
		if r.ends != "" && r.what == "dates" {
			notes = append(notes, r.at+" keeps its day from month to month, as in Excel's Series dialog: for the end of each month, give the next one too ("+r.ends+")")
		}
		if r.what != "copied" || !held {
			continue
		}
		if len(r.seeds) == 1 && r.seeds[0].Kind == grid.Number {
			numbers = append(numbers, r.at)
		} else {
			texts = append(texts, r.at)
		}
	}
	if len(numbers) > 0 && o.Step == (series.Step{}) {
		notes = append(notes, fmt.Sprintf("a number is only copied, as in Excel (%s): to count on, give the next one too, or --step 1", listOf(numbers, 5)))
	}
	if len(texts) > 0 {
		notes = append(notes, fmt.Sprintf("only copied, as in Excel: %s", listOf(texts, 5)))
	}
	return notes
}

var untilMonth = regexp.MustCompile(`^(\d{4})-(\d{2})$`)

// shownInput is a value as it was typed.
func shownInput(v input.Value) string {
	if v.Kind == grid.Text {
		return v.Text
	}
	return cmp.Or(v.Typed, grid.FormatNumber(v.Num))
}

// until counts the cells up to the last value at or before one given.
func until(runs []fillRun, along int, end input.Value, d1904 bool) (int, error) {
	var on []fillRun
	for _, r := range runs {
		if !r.s.Copied {
			on = append(on, r)
		}
	}
	shown := shownInput(end)
	if len(on) == 0 {
		return 0, fmt.Errorf("--until %s: %s is only copied, so it reaches no value: give a step (--step 1), or how many cells there are (--count)", shown, runs[0].at)
	}
	if len(on) > 1 {
		return 0, fmt.Errorf("--until %s: %d series go on here (%s, %s); say how many cells there are (--count)", shown, len(on), on[0].at, on[1].at)
	}
	r := on[0]
	first, err := r.s.At(0)
	if err != nil {
		return 0, err
	}
	next, err := r.s.At(along)
	if err != nil {
		return 0, err
	}
	if next.Kind == series.Text || next.Copy {
		for i := range 100_000 {
			v, err := r.s.At(i)
			if err != nil {
				return 0, err
			}
			if strings.EqualFold(strings.TrimSpace(r.shown(v, d1904)), strings.TrimSpace(shown)) {
				return i + 1, nil
			}
		}
		return 0, fmt.Errorf("--until %s: the series from %s never comes to it; a text is met as the cells have it, or give --count", shown, r.at)
	}
	stop := end.Num
	if r.what == "dates" {
		day := func(y, m int) {
			stop = math.Floor(grid.TimeToSerial(time.Date(y, time.Month(m)+1, 0, 0, 0, 0, 0, time.UTC)))
		}
		if g := untilMonth.FindStringSubmatch(end.Text); g != nil {
			y, _ := strconv.Atoi(g[1])
			m, _ := strconv.Atoi(g[2])
			day(y, m)
			end.Kind = grid.Number
		} else if end.Kind == grid.Number && !end.Fmt.Kind.IsTemporal() && end.Num >= 1900 && end.Num <= 9999 && end.Num == math.Trunc(end.Num) {
			day(int(end.Num), 12) // --until 2027: to the end of that year
		}
		if d1904 {
			stop -= 1462
		}
	}
	if end.Kind != grid.Number {
		return 0, fmt.Errorf("--until %s: %s goes on in %s, so the end is one too", shown, r.at, map[bool]string{true: "dates (2026-12-31)", false: "numbers"}[r.what == "dates"])
	}
	from := r.seeds[0].Num
	if !first.Copy {
		from = first.Num
	}
	last, err := r.s.At(along + len(r.seeds) - 1)
	if err != nil {
		return 0, err
	}
	if last.Num == from {
		return 0, fmt.Errorf("--until %s: the series from %s stays where it is; give --count", shown, r.at)
	}
	up := last.Num > from
	if up && stop < from || !up && stop > from {
		return 0, fmt.Errorf("--until %s: the series from %s goes %s, away from it", shown, r.at, map[bool]string{true: "up", false: "down"}[up])
	}
	// The digits Excel keeps decide: 0.1 by 0.1 until 0.3 has three cells.
	slack := math.Abs(stop) * 1e-14
	for i := along; ; i++ {
		v, err := r.s.At(i)
		if err != nil {
			return i, nil // the last date Excel has
		}
		if up && v.Num > stop+slack || !up && v.Num < stop-slack {
			return i, nil
		}
		if i > grid.MaxRows {
			return 0, errors.New("the series is longer than a sheet: check --step and --until")
		}
	}
}

// heldIn counts the cells of r that hold something.
func (e *Editor) heldIn(sheet string, r grid.Range) (cells int) {
	s := e.wb.Sheet(sheet)
	in := r.Intersect(s.Used())
	for row := in.R1; row <= in.R2 && !in.Empty(); row++ {
		for col := in.C1; col <= in.C2; col++ {
			if c := s.At(row, col); c != nil && !c.IsEmpty() {
				cells++
			}
		}
	}
	return cells
}

// checkTotals refuses to fill over an Excel table's total row, where Excel puts
// a value's text in place of the total.
func (e *Editor) checkTotals(sheet string, r grid.Range) error {
	for _, t := range e.tablesOn(sheet) {
		x := grid.Range{R1: t.ref.R2 - t.totals + 1, C1: t.ref.C1, R2: t.ref.R2, C2: t.ref.C2}.Intersect(r)
		if t.totals > 0 && !x.Empty() {
			return &CannotDo{fmt.Sprintf("row %d is the total row of Excel table %s, and the fill would write over it: put rows in above it first", x.R1, t), fmt.Sprintf("sheets rows insert <file> %s!%d --count N", cliSheet(sheet), x.R1)}
		}
	}
	return nil
}

// growFilled has the Excel table a fill leaves by its last row or column take
// in the cells it goes on to, as Excel does. header is its header row, where the
// fill runs along it.
func (e *Editor) growFilled(sheet string, start, all grid.Range, right bool) (note string, header int, err error) {
	for _, t := range e.tablesOn(sheet) {
		if t.ref.Intersect(start).Empty() {
			continue
		}
		if right && t.headers > 0 && start.R1 <= t.ref.R1 && t.ref.R1 <= start.R2 && start.C2 <= t.ref.C2 {
			header = t.ref.R1
		}
		to := t.ref
		if right && start.C2 <= t.ref.C2 {
			to.C2 = max(to.C2, all.C2)
		} else if !right && start.R2 <= t.ref.R2 && t.totals == 0 {
			to.R2 = max(to.R2, all.R2)
		}
		if to == t.ref {
			continue
		}
		// Only over cells that are free: Excel's own rule for what it takes in.
		free := to
		if right {
			free.C1 = t.ref.C2 + 1
		} else {
			free.R1 = t.ref.R2 + 1
		}
		if held := e.heldIn(sheet, free); held > 0 {
			continue
		}
		if _, err := e.ResizeTable(t.name, to); err != nil {
			var no *CannotDo
			if errors.As(err, &no) {
				continue // it stays as it is, the cells filled beside it
			}
			return "", 0, err
		}
		note = fmt.Sprintf("Excel table %s took in the cells beyond its edge, as in Excel: it is now %s", t.name, to)
	}
	return note, header, nil
}

// fillCopies copies the starting cells over the rest, over and over, without
// their notes.
func (e *Editor) fillCopies(sheet string, start, rest grid.Range, right bool, header int) error {
	paste := func(src, dst grid.Range) error {
		o := CopyOptions{noNotes: true}
		if header > 0 && src.R1 == header {
			o = CopyOptions{Formats: true}
		}
		_, err := e.CopyRange(sheet, src, sheet, dst, o)
		return err
	}
	size, long := start.Rows(), rest.Rows()
	if right {
		size, long = start.Cols(), rest.Cols()
	}
	parts := [][2]grid.Range{{start, rest}}
	if left := long % size; left != 0 { // the last round is cut short
		whole, cut, src := rest, rest, start
		if right {
			whole.C2, cut.C1, src.C2 = rest.C2-left, rest.C2-left+1, start.C1+left-1
		} else {
			whole.R2, cut.R1, src.R2 = rest.R2-left, rest.R2-left+1, start.R1+left-1
		}
		parts = [][2]grid.Range{{src, cut}}
		if !whole.Empty() {
			parts = append(parts, [2]grid.Range{start, whole})
		}
	}
	for _, p := range parts {
		src, dst := p[0], p[1]
		if header == 0 {
			if err := paste(src, dst); err != nil {
				return err
			}
			continue
		}
		// A table's header row holds the names of its columns, set apart.
		for _, rows := range [][2]int{{src.R1, header - 1}, {header, header}, {header + 1, src.R2}} {
			if rows[0] > rows[1] {
				continue
			}
			a, b := src, dst
			a.R1, a.R2, b.R1, b.R2 = rows[0], rows[1], rows[0], rows[1]
			if err := paste(a, b); err != nil {
				return err
			}
		}
	}
	return nil
}

// fillHeader names the columns a fill along a table's header row adds: a name
// the table has gets a number, as in Excel (Date, Date2).
func (e *Editor) fillHeader(sheet string, row int, start, rest grid.Range, s *series.Series) error {
	for col := rest.C1; col <= rest.C2; col++ {
		v, err := s.At(col - start.C1)
		if err != nil {
			return err
		}
		name := v.Text
		if v.Copy {
			name = e.wb.Sheet(sheet).Get(row, start.C1+v.From).Text
		}
		used := map[string]bool{}
		for _, t := range e.tablesOn(sheet) {
			if t.ref.R1 != row || col < t.ref.C1 || col > t.ref.C2 {
				continue
			}
			for c := t.ref.C1; c < rest.C1; c++ {
				used[strings.ToLower(e.wb.Sheet(sheet).Get(row, c).Text)] = true
			}
			for c := rest.C1; c < col; c++ {
				got, err := e.f.GetCellValue(sheet, grid.CellName(row, c))
				if err != nil {
					return err
				}
				used[strings.ToLower(got)] = true
			}
		}
		unique := name
		for n := 2; used[strings.ToLower(unique)]; n++ {
			unique = name + strconv.Itoa(n)
		}
		if err := e.Set(sheet, row, col, input.Value{Kind: grid.Text, Text: unique}); err != nil {
			return err
		}
	}
	return nil
}

var condPriority = regexp.MustCompile(`\spriority="\d+"`)

// joinFilledConds makes the rules a fill put down one with the rules they come
// from: Excel's fill has a rule go on over the cells, where a copy gives them one
// of their own. Rules sheets cond recorded are left as the copy made them.
func (e *Editor) joinFilledConds(sheet string, start, rest grid.Range) {
	sec := e.patches.conds[sheet]
	if sec == nil {
		return
	}
	recorded := func(rs []grid.Range) bool {
		return slices.ContainsFunc(e.condRecords(sheet), func(r Record) bool { return sameCells(r.Areas, rs) })
	}
	for _, list := range []*[][]byte{&sec.blocks, &sec.ext} {
		for i := 0; i < len(*list); i++ {
			from := sqrefRanges(condSqref((*list)[i]))
			if len(from) == 0 || !overlaps(from, []grid.Range{start}) || recorded(from) {
				continue
			}
			at := topLeft(from)
			body := condPriority.ReplaceAllString(string(ruleBody((*list)[i])), "")
			for j := len(*list) - 1; j > i; j-- {
				to := sqrefRanges(condSqref((*list)[j]))
				if len(to) == 0 || !within(to, rest) || recorded(to) {
					continue
				}
				was := topLeft(to)
				el := ruleFormulas(bytes.Clone((*list)[j]), func(f string) string { return formula.Shift(f, at[0]-was[0], at[1]-was[1]) })
				joined := joinRanges(append(slices.Clone(from), to...))
				if condPriority.ReplaceAllString(string(ruleBody(el)), "") != body || topLeft(joined) != at {
					continue
				}
				from = joined
				(*list)[i] = withSqref((*list)[i], func(string) string { return sqrefOfRanges(joined) })
				*list = slices.Delete(*list, j, j+1)
			}
		}
	}
}
