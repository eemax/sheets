package engine

import (
	"math"
	stdslices "slices"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// Book is the workbook the engine reads.
type Book interface {
	// Cell gives a cell's content: its value (for a formula, the result
	// the file stored, if any) and its formula ("" for a constant or a
	// blank).
	Cell(sheet string, row, col int) (v Value, formula string)
	// Extent bounds a sheet's cells: references to whole columns or rows
	// read no further. ok is false when there is no such sheet.
	Extent(sheet string) (rows, cols int, ok bool)
	// Name gives the formula a defined name stands for, as seen from a
	// sheet (a name scoped to that sheet first).
	Name(name, sheet string) (string, bool)
}

// PresentBook can leave out empty cells when an aggregate reads a range.
// EachPresent visits in row order, stopping when visit returns false. It
// must include formulas, unknown cells and array results even where the
// file stores no cell. If it cannot, it returns false without any visits.
type PresentBook interface {
	EachPresent(sheet string, a Area, visit func(row, col int) bool) bool
}

// Even an empty range can take time to walk, without a single cell read
// to ask whether the caller is still waiting.
func (e *Engine) present(b PresentBook, sheet string, a Area, visit func(int, int) bool) bool {
	ok := b.EachPresent(sheet, a, visit)
	if ok && e.Watch != nil {
		e.lookUp()
	}
	return ok
}

// SheetsBook is a Book that knows at once whether there is a sheet of a name. Extent may go
// through all of its cells, which every reference with a sheet's name would ask for.
type SheetsBook interface {
	HasSheet(sheet string) bool
}

func (e *Engine) hasSheet(sheet string) bool {
	if b, ok := e.book.(SheetsBook); ok {
		return b.HasSheet(sheet)
	}
	_, _, ok := e.book.Extent(sheet)
	return ok
}

// ArrayBook is a Book that knows array formulas.
type ArrayBook interface {
	// ArrayAt gives the array formula covering a cell: its anchor and the
	// range its result fills. ok is false outside array formulas.
	ArrayAt(sheet string, row, col int) (anchorRow, anchorCol int, fill Area, ok bool)
}

// KeptBook is a Book that gives some formulas as the values stored for them,
// without their text: KeptFormula says what such a cell holds, "" for one that
// Cell answers whole.
type KeptBook interface {
	KeptFormula(sheet string, row, col int) string
}

// formulaIn is the formula a cell holds, "" for none, whether it is computed or
// taken at its stored result.
func (e *Engine) formulaIn(sheet string, row, col int) string {
	_, text := e.book.Cell(sheet, row, col)
	if kb, ok := e.book.(KeptBook); ok && text == "" {
		return kb.KeptFormula(sheet, row, col)
	}
	return text
}

// StartBook is a Book that knows the first row and column a sheet uses, as
// Extent gives the last: what a LAMBDA gives from before them is not known.
type StartBook interface {
	Start(sheet string) (row, col int)
}

// HiddenBook is a Book that knows which rows are hidden: SUBTOTAL and
// AGGREGATE leave them out.
type HiddenBook interface {
	RowHidden(sheet string, row int) bool
	// Filtered tells whether a filter is in use on the sheet, its own or a
	// table's.
	Filtered(sheet string) bool
}

// Engine computes formulas of a Book, each once, until Reset.
type Engine struct {
	book     Book
	Date1904 bool
	// Now is the time NOW and TODAY give.
	Now func() time.Time
	// Override, when set, gives a formula cell's value instead of
	// computing it (results taken as stored, say).
	Override func(sheet string, row, col int) (Value, bool)

	memo   map[cellKey]Value
	arrays map[cellKey]*Arr
	busy   map[cellKey]bool
	parsed map[string]parsed
	before map[string]parsed // see parse
	texts  textOrder
	reads  map[string]*textRead
	// Patterns read, by their texts, and the steps all matches took.
	patterns map[string]*rxProgram
	// patternSize is how many instructions they make together.
	patternSize int
	matching    int
	runaways    int // how many formulas went beyond the steps their LAMBDAs may take
	naming      int // how many names are being worked out, one within the other
	nested      int // how deep the LAMBDAs at work are in parts of formulas
	// cycle is set when a circular reference was met.
	Cycle bool

	// Watch, when set, is asked now and then while a formula is worked out: true
	// ends that, and the formula is unknown for want of time (OutOfTime), as are all
	// after it.
	Watch func() bool
	// Plain has every formula read its cells one by one, with nothing kept of them
	// (see columns.go): what the quick ways are held to.
	Plain bool

	kept             kept
	space            formulaSpace
	work, look       int // see tick
	late             bool
	lowerOf, lowered string // see lower
}

type parsed struct {
	n   *node
	err error
}

type cellKey struct {
	sheet    string
	row, col int
}

func key(sheet string, row, col int) cellKey {
	return cellKey{strings.ToLower(sheet), row, col}
}

// New returns an engine over a book.
func New(b Book) *Engine {
	return &Engine{book: b, Now: time.Now, memo: map[cellKey]Value{}, arrays: map[cellKey]*Arr{}, busy: map[cellKey]bool{}, parsed: map[string]parsed{}}
}

// Reset forgets computed results, after the book changed.
func (e *Engine) Reset() {
	e.memo = map[cellKey]Value{}
	e.arrays = map[cellKey]*Arr{}
	e.busy = map[cellKey]bool{}
	e.kept = kept{}
}

// Resume has the engine go on after it was stopped, by Watch or by a panic: the results it
// came to stay, and what it could not tell is worked out again when it is next asked for,
// for want of time may have been why. What it kept of columns may be half made: that goes.
func (e *Engine) Resume() {
	for k, v := range e.memo {
		if unknownValue(v) {
			delete(e.memo, k)
		}
	}
	e.busy, e.kept = map[cellKey]bool{}, kept{}
	e.late, e.look, e.naming, e.nested = false, 0, 0, 0
}

// ErrCycle is the value of a formula in a circular reference.
const ErrCycle = "#CYCLE!"

// Unsupported is the error value of a formula the engine cannot compute
// (a function it does not have, a link to another workbook); Str holds
// "#UNSUPPORTED" and Note says why.
const ErrUnsupported = "#UNSUPPORTED"

// Result is a computed cell.
type Result struct {
	V Value
	// Why says what the engine could not do, for ErrUnsupported.
	Why string
}

// Compute gives the value of a formula cell, as Excel shows it.
func (e *Engine) Compute(sheet string, row, col int) Value {
	k := cellKey{e.lower(sheet), row, col}
	if v, ok := e.memo[k]; ok {
		return v
	}
	if e.Override != nil {
		if v, ok := e.Override(sheet, row, col); ok {
			e.memo[k] = v
			return v
		}
	}
	_, text := e.book.Cell(sheet, row, col)
	if text == "" {
		v, _ := e.book.Cell(sheet, row, col)
		return v
	}
	if e.busy[k] {
		e.Cycle = true
		return errv(ErrCycle)
	}
	e.busy[k] = true
	defer delete(e.busy, k)
	v := e.evalCell(sheet, row, col, text)
	e.memo[k] = v
	return v
}

// Forget has a formula's result unknown for all that reads it from now on.
func (e *Engine) Forget(sheet string, row, col int, why string) {
	e.kept.forget(key(sheet, row, col))
	e.memo[key(sheet, row, col)] = Unknown("it reads " + grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}) + ", whose result is unknown here (" + why + ")")
}

// ArrayOf gives the whole result of an array formula computed so far.
func (e *Engine) ArrayOf(sheet string, row, col int) (*Arr, bool) {
	a, ok := e.arrays[key(sheet, row, col)]
	return a, ok
}

// TakeArray retrieves and removes the array left by Eval. When checking
// a file, its stored values must stand for this array in all later reads.
// The columns built from those same stored values are still good.
func (e *Engine) TakeArray(sheet string, row, col int) (*Arr, bool) {
	k := key(sheet, row, col)
	a, ok := e.arrays[k]
	delete(e.arrays, k)
	return a, ok
}

// Eval computes a formula as if it stood in a cell, without storing it.
func (e *Engine) Eval(sheet string, row, col int, text string) Value {
	return e.evalCell(sheet, row, col, text)
}

func (e *Engine) parse(text string) (*node, error) {
	if p, ok := e.parsed[text]; ok {
		return p.n, p.err
	}
	p, ok := e.before[text]
	if !ok {
		p.n, p.err = Parse(text)
	}
	if len(e.parsed) >= parsedMost {
		e.before, e.parsed = e.parsed, map[string]parsed{}
	}
	e.parsed[text] = p
	return p.n, p.err
}

// parsedMost is how many formulas are kept as read, and as many from before them: those a
// column is full of, each with its own row, are read once and are much to keep.
const parsedMost = 4096

func (e *Engine) evalCell(sheet string, row, col int, text string) (v Value) {
	defer func(naming, nested int, previous formulaSpace) {
		e.space = previous // a referenced formula has a budget of its own
		switch p := recover(); p.(type) {
		case nil:
		case outOfTime:
			e.naming, e.nested = naming, nested
			v = unsupported(OutOfTime)
		case outOfSpace:
			e.naming, e.nested = naming, nested
			v = unsupported(spaceWhy)
		default:
			panic(p)
		}
	}(e.naming, e.nested, e.space)
	e.space = formulaSpace{}
	e.tick(1)
	n, err := e.parse(text)
	if err != nil {
		return unsupported(err.Error())
	}
	var fill Area
	array := false
	if ab, ok := e.book.(ArrayBook); ok {
		if ar, ac, f, ok := ab.ArrayAt(sheet, row, col); ok && ar == row && ac == col {
			array, fill = true, f
		}
	}
	// A cell this one reads is worked out for both systems, whatever this
	// one was being worked out for when it asked.
	defer func(s textSystem) { e.texts.system = s }(e.texts.system)
	e.texts.system = bothSystems
	v, a := e.evalOnce(sheet, row, col, n, array, fill)
	if byTextOrder(v) {
		// The order matters only if it changes the result.
		e.texts.system = macSystem
		v1, a1 := e.evalOnce(sheet, row, col, n, array, fill)
		if !unknownValue(v1) {
			agree := true
			for system := windowsSystem; system < systemCount; system++ {
				e.texts.system = system
				if v2, a2 := e.evalOnce(sheet, row, col, n, array, fill); !sameValue(v1, v2) || !sameArr(a1, a2) {
					agree = false
					break
				}
			}
			if agree {
				v, a = v1, a1
			}
		}
	}
	if a != nil {
		e.arrays[key(sheet, row, col)] = a
	}
	return v
}

// evalOnce computes a formula, texts ordered as e.texts says: its value, and
// an array formula's whole result.
func (e *Engine) evalOnce(sheet string, row, col int, n *node, array bool, fill Area) (Value, *Arr) {
	var failed *Value
	c := &ctx{e: e, sheet: sheet, row: row, col: col, arr: array, array: array, root: n, failed: &failed, calls: &effort{}, whole: &wholeEnd{rows: -1}}
	v := c.eval(n)
	if failed != nil {
		return *failed, nil
	}
	if c.calls.near {
		return unsupported("its LAMBDAs call themselves about as deep as Excel goes: whether it is #NUM! there is not known"), nil
	}
	if unknownValue(v) {
		return v, nil
	}
	if strays(v) {
		return c.unfollowed(), nil
	}
	if array {
		a := c.toArr(v)
		if a.Full != 0 || c.wholeRef(v) {
			// It fills the sheet, or shows #SPILL!; an array formula over some
			// cells (entered with Ctrl+Shift+Enter) shows as much as fits.
			if fill.Rows() < 2 {
				return c.fail(unsupported("its result fills a whole column, which Excel shows as #SPILL! below row 1: give the rows (A2:A100), or @A:A for the cell in the formula's row")), nil
			}
			a = c.spread(v)
			if a = c.lengthened(a, min(fill.Rows(), a.height())); a.tailHas(isSpan) {
				c.unfollowed()
			}
			a = a.solid()
		}
		if refs(a) || a.has(func(x Value) bool { return x.Kind == Func }) {
			// Elements that are references (INDEX over an array) show the
			// values they refer to.
			b := c.newArr(a.Rows, a.Cols)
			for i, x := range a.V {
				if b.V[i] = c.child(false).scalar(x); x.Kind == Func {
					b.V[i] = finalScalar(x)
				}
			}
			a = b
		}
		if failed != nil {
			return *failed, nil
		}
		return finalScalar(a.At(0, 0)), a
	}
	v = finalScalar(c.scalar(v))
	if failed != nil {
		return *failed, nil
	}
	return v, nil
}

func unknownValue(v Value) bool { return v.Kind == Error && v.Str == ErrUnsupported }

// sameValue tells whether two results are one, to the last bit.
func sameValue(a, b Value) bool {
	return a.Kind == b.Kind && a.Num == b.Num && a.Str == b.Str && a.Bool == b.Bool && !unknownValue(b)
}

func sameArr(a, b *Arr) bool {
	if a == nil || b == nil {
		return a == b
	}
	return a.Rows == b.Rows && a.Cols == b.Cols && stdslices.EqualFunc(a.V, b.V, sameValue)
}

// finalScalar is a formula's result as a cell holds it: a blank read
// through a reference shows as 0.
func finalScalar(v Value) Value {
	switch v.Kind {
	case Empty:
		return num(0)
	case Func:
		return errv(ErrCalc) // =LAMBDA(x,x)
	}
	v.ofNumber = false // a cell holds a text like any other
	return v
}

// Unknown is a value the engine is told (Override) nobody knows, and why:
// what reads it is unknown too.
func Unknown(why string) Value { return unsupported(why) }

func unsupported(why string) Value { return Value{Kind: Error, Str: ErrUnsupported}.withWhy(why) }

func (v Value) withWhy(why string) Value {
	v.Arr = &Arr{V: []Value{{Kind: Text, Str: why}}}
	return v
}

// Why says why a value is ErrUnsupported.
func (v Value) Why() string {
	if v.Kind == Error && v.Str == ErrUnsupported && v.Arr != nil && len(v.Arr.V) > 0 {
		return v.Arr.V[0].Str
	}
	return ""
}

// cellValue is what a reference to a cell reads: a constant, or a
// formula's result, computed when needed.
func (e *Engine) cellValue(sheet string, row, col int) Value {
	if isExternal(sheet) {
		return e.externalCell(sheet, row, col)
	}
	e.tick(1)
	v, text := e.book.Cell(sheet, row, col)
	if text != "" {
		return e.Compute(sheet, row, col)
	}
	if ab, ok := e.book.(ArrayBook); ok {
		if ar, ac, fill, ok := ab.ArrayAt(sheet, row, col); ok && (ar != row || ac != col) {
			if v := e.Compute(sheet, ar, ac); unknownValue(v) || v.Kind == Error && v.Str == ErrCycle {
				return v
			}
			if a := e.arrays[key(sheet, ar, ac)]; a != nil {
				// As Excel fills an array formula's range: a single row
				// or column repeats, and #N/A lies beyond the result.
				i, j := row-fill.R1, col-fill.C1
				if a.Rows == 1 {
					i = 0
				}
				if a.Cols == 1 {
					j = 0
				}
				if i < a.Rows && j < a.Cols {
					return finalScalar(a.At(i, j))
				}
				return errv(ErrNA)
			}
		}
	}
	return v
}

// ctx evaluates one formula: its cell (for relative names, implicit
// intersection and ROW()), and whether it is evaluated as an array.
type ctx struct {
	e        *Engine
	sheet    string
	row, col int
	arr      bool
	array    bool // the formula itself is an array formula, wherever in it we are
	whole    *wholeEnd
	named    bool // in a name's formula, which Excel evaluates in its own way
	direct   bool // the argument itself of a function that takes a reference (see plain.go)
	within   bool // somewhere in the arguments of one, or of IF and its like
	over     bool // in one that takes a reference, itself where an array is wanted
	root     *node
	locals   map[string]Value // LET names
	ones     map[string]bool  // those that may be arrays of one (see oneArray)
	// failed holds the first thing met that the engine cannot compute,
	// shared by the whole formula.
	failed **Value
	// calls counts what LAMBDAs do, shared likewise; depth is how many of them
	// are at work, one within the other, here.
	calls   *effort
	depth   int
	stack   int  // what they hold (see stackMost)
	helpers int  // how many of MAP and its like are
	handing bool // in one whose result another function reads
}

// cell reads a cell for the formula, noting a result the engine cannot
// know.
func (c *ctx) cell(sheet string, row, col int) Value {
	v := c.e.cellValue(sheet, row, col)
	if v.Kind == Error && (v.Str == ErrUnsupported || v.Str == ErrCycle) {
		c.fail(v)
	}
	return v
}

func (c *ctx) child(arr bool) *ctx {
	d := *c
	d.arr, d.direct, d.within, d.over = arr, false, c.within || arr, false
	return &d
}

func (c *ctx) eval(n *node) Value {
	if n.plus {
		if v := c.evaluated(n); v.Kind != Ref {
			return v
		} else if c.lifts(v) {
			return arrOf(c.spread(v))
		} else {
			return c.scalar(v)
		}
	}
	return c.evaluated(n)
}

func (c *ctx) evaluated(n *node) Value {
	if c.depth > 0 {
		return c.counted(n)
	}
	if n.kind == nCall || n.kind == nBinary && c.arr {
		if v, ok := c.constant(n); ok {
			return v
		}
	}
	return c.evalNode(n)
}

func (c *ctx) evalNode(n *node) Value {
	switch n.kind {
	case nNum:
		return num(n.num)
	case nStr:
		return str(n.str)
	case nBool:
		return boolean(n.b)
	case nErr:
		return errv(n.str)
	case nMissing:
		return Value{Kind: Empty, Str: missing}
	case nArray:
		return arrOf(n.arr)
	case nRef:
		sheet := n.sheet
		if sheet == "" {
			sheet = c.sheet
		} else if isExternal(sheet) {
			if _, _, why := c.e.externalSheet(sheet); why != "" {
				return c.fail(unsupported(why))
			}
		} else if !c.e.hasSheet(sheet) {
			return errv(ErrRef)
		}
		return Value{Kind: Ref, Ref: &RefV{Sheet: sheet, Areas: []Area{n.area}}}
	case nName:
		return c.name(n)
	case nUnary:
		return c.lift1(c.operand(n.args[0]), func(v Value) Value {
			x, err := toNumber(v)
			if err != nil {
				return c.known(*err)
			}
			return num(-x)
		})
	case nPercent:
		return c.lift1(c.operand(n.args[0]), func(v Value) Value {
			x, err := toNumber(v)
			if err != nil {
				return *err
			}
			return num(x / 100)
		})
	case nBinary:
		switch n.str {
		case ":":
			return c.rangeOp(c.own(c.eval(n.args[0])), c.own(c.eval(n.args[1])))
		case " ":
			return c.intersect(c.own(c.eval(n.args[0])), c.own(c.eval(n.args[1])))
		}
		a, b := c.operand(n.args[0]), c.operand(n.args[1])
		if n == c.root && !n.paren && (n.str == "+" || n.str == "-") {
			return c.lift2(a, b, func(x, y Value) Value { return c.known(c.lastSum(n.str, x, y)) })
		}
		return c.binary(n.str, a, b)
	case nUnion:
		var areas []Area
		sheet := ""
		for _, a := range n.args {
			v := c.own(c.eval(a))
			if v.Kind == Error {
				return v
			}
			if v.Kind != Ref {
				return errv(ErrValue)
			}
			if sheet != "" && !strings.EqualFold(sheet, v.Ref.Sheet) {
				return errv(ErrValue)
			}
			sheet = v.Ref.Sheet
			c.e.space.reserve(1, len(v.Ref.Areas))
			areas = append(areas, v.Ref.Areas...)
		}
		return Value{Kind: Ref, Ref: &RefV{Sheet: sheet, Areas: areas}}
	case nCall:
		return c.call(n)
	case nInvoke:
		return c.invoke(c.eval(n.args[0]), n.args[1:])
	case nFunc:
		return Value{Kind: Func, Fn: &function{name: n.str}}
	case nValue:
		return n.val
	}
	return errv(ErrValue)
}

// missing marks an argument left out.
const missing = "\x00missing"

func isMissing(v Value) bool { return v.Kind == Empty && v.Str == missing }

func (c *ctx) name(n *node) Value {
	up := strings.ToUpper(n.str)
	if n.sheet == "" {
		if v, ok := c.locals[up]; ok {
			return c.first(v)
		}
	}
	sheet := c.sheet
	if n.sheet != "" {
		sheet = n.sheet
	}
	text, ok := c.e.book.Name(n.str, sheet)
	if !ok {
		return errv(ErrName)
	}
	p, err := c.e.parse(text)
	if err != nil {
		return c.fail(unsupported("the name " + n.str + " " + err.Error()))
	}
	// A name's formula knows nothing of LET's names around it:
	// LET(Base,5,Tot) with Tot for Base*2 goes by the workbook's Base.
	d := *c
	d.named, d.locals, d.ones = true, nil, nil
	// It is an array formula, wherever it is read: with Twice for A1:A8*2,
	// =SUM(Twice) adds all eight, and =Twice is the first.
	d.arr = true
	if n.sheet != "" {
		d.sheet = n.sheet // its own words are read on the sheet it was looked up on
	}
	if c.e.naming++; c.e.naming > 64 {
		c.e.naming--
		return c.fail(unsupported("its names are defined through each other"))
	}
	v := d.eval(p)
	c.e.naming--
	return v
}

// ---- values of references ----

// bounded is an area clipped to its sheet's cells.
func (c *ctx) bounded(sheet string, a Area) Area {
	rows, cols, ok := c.e.extent(sheet)
	if !ok {
		return Area{1, 1, 0, 0}
	}
	// Whole columns and rows stop at the sheet's last cell.
	if a.R2 == maxRows && a.R1 < a.R2 && rows < a.R2 {
		a.R2 = max(c.lastRow(sheet), a.R1-1)
	}
	if a.C2 == grid.MaxCols && cols < a.C2 {
		a.C2 = max(cols, a.C1-1)
	}
	if isExternal(sheet) {
		// Past the last value kept is not blank, but not known.
		a.R2, a.C2 = max(a.R2, a.R1), max(a.C2, a.C1)
	}
	return a
}

// scalar turns a value into one value: a reference to one cell reads it;
// a reference to several, in a formula not evaluated as an array, takes
// the cell in the formula's row or column (implicit intersection); an
// array gives its first value.
func (c *ctx) scalar(v Value) Value {
	switch v.Kind {
	case Ref:
		r := v.Ref
		if len(r.Areas) != 1 {
			return errv(ErrValue)
		}
		a := r.Areas[0]
		if a.R1 == a.R2 && a.C1 == a.C2 {
			return c.cell(r.Sheet, a.R1, a.C1)
		}
		if c.arr {
			// In an array formula a range in a scalar slot is an array,
			// which the caller lifts. One that reaches here was not
			// lifted: Excel would take it element by element.
			return c.fail(unsupported(collapsed))
		}
		// Implicit intersection: the cell of a column in the formula's
		// row, or of a row in its column (whatever the sheet).
		row, col := c.here()
		switch {
		case a.C1 == a.C2 && row >= a.R1 && row <= a.R2:
			return c.cell(r.Sheet, row, a.C1)
		case a.R1 == a.R2 && col >= a.C1 && col <= a.C2:
			return c.cell(r.Sheet, a.R1, col)
		}
		return errv(ErrValue)
	case Array:
		if len(v.Arr.V) == 0 {
			return errv(ErrValue)
		}
		if isSpan(v.Arr.V[0]) {
			return c.unfollowed()
		}
		if c.arr && len(v.Arr.V) > 1 {
			return c.fail(unsupported(collapsed))
		}
		return c.scalar(v.Arr.V[0])
	}
	return v
}

// collapsed says why an array formula is unknown when a function took
// one value of an array Excel would go through element by element.
const collapsed = "it is an array formula with a function the sheets calculator does not apply element by element"

// toArr reads a value as an array: a reference's cells (bounded to its
// sheet), an array as is, a scalar as a 1×1 array.
func (c *ctx) toArr(v Value) *Arr {
	switch v.Kind {
	case Array:
		return v.Arr
	case Ref:
		r := v.Ref
		if len(r.Areas) != 1 {
			a := c.newArr(1, 1)
			a.V[0] = errv(ErrValue)
			return a
		}
		ar := c.bounded(r.Sheet, r.Areas[0])
		rows, cols := ar.Rows(), ar.Cols()
		if rows <= 0 || cols <= 0 {
			// Past the last cell filled: one row of blanks.
			return c.newArr(1, max(cols, 1))
		}
		if a := c.keptArr(r.Sheet, ar); a != nil {
			return a
		}
		a := c.newArr(rows, cols)
		for i := 0; i < rows; i++ {
			for j := 0; j < cols; j++ {
				a.V[i*cols+j] = c.cell(r.Sheet, ar.R1+i, ar.C1+j)
			}
		}
		return a
	}
	a := c.newArr(1, 1)
	a.V[0] = v
	return a
}

// lifts tells whether a value applies element by element where one value
// is expected: an array always (an array constant works so in any
// formula), a reference to several cells only in array evaluation (in a
// normal formula it gives the cell in the formula's row or column).
func (c *ctx) lifts(v Value) bool {
	if v.Kind == Array {
		return !v.Arr.one()
	}
	return c.arr && isMulti(v)
}

// intersects tells whether implicit intersection finds a cell of a
// reference: a column the formula's row crosses, or a row its column
// crosses.
func (c *ctx) intersects(v Value) bool {
	if v.Kind != Ref || len(v.Ref.Areas) != 1 {
		return false
	}
	a := v.Ref.Areas[0]
	row, col := c.here()
	return a.C1 == a.C2 && row >= a.R1 && row <= a.R2 || a.R1 == a.R2 && col >= a.C1 && col <= a.C2
}

// isMulti tells whether a value holds several values (an array, or a
// reference to more than one cell).
func isMulti(v Value) bool {
	switch v.Kind {
	case Array:
		return !v.Arr.one()
	case Ref:
		if len(v.Ref.Areas) != 1 {
			return true
		}
		a := v.Ref.Areas[0]
		return a.R1 != a.R2 || a.C1 != a.C2
	}
	return false
}

// each walks the values of an argument that takes references: the cells
// of a reference (bounded to their sheet, row by row), an array's values,
// or the value itself. fromRef tells the callback whether a value came
// from a cell (where text and logical values are skipped by SUM and the
// like) or was given directly. Empty cells in a reference may be skipped.
// Where they matter (as in LCM), call eachValue with skipBlanks false.
func (c *ctx) each(v Value, fn func(x Value, fromRef bool) bool) {
	c.eachValue(v, true, fn)
}

// eachValue can skip blanks in a reference, never in an array: COUNTA
// counts the latter. Read even the sparse cells through cell, for formulas,
// cycles and unknowns, and stop at the same first error as a dense walk.
func (c *ctx) eachValue(v Value, skipBlanks bool, fn func(x Value, fromRef bool) bool) {
	switch v.Kind {
	case Ref:
		var b PresentBook
		if skipBlanks && !c.e.Plain && !isExternal(v.Ref.Sheet) {
			b, _ = c.e.book.(PresentBook)
		}
		for _, area := range v.Ref.Areas {
			a := c.bounded(v.Ref.Sheet, area)
			if b != nil && a.Rows()*a.Cols() >= keptFrom {
				more := true
				if c.e.present(b, v.Ref.Sheet, a, func(r, col int) bool {
					more = fn(c.cell(v.Ref.Sheet, r, col), true)
					return more
				}) {
					if !more {
						return
					}
					continue
				}
			}
			if ks := c.e.columnsOf(v.Ref.Sheet, a, false); ks != nil {
				if !c.eachKept(ks, a, fn) {
					return
				}
				continue
			}
			for r := a.R1; r <= a.R2; r++ {
				for col := a.C1; col <= a.C2; col++ {
					if !fn(c.cell(v.Ref.Sheet, r, col), true) {
						return
					}
				}
			}
		}
	case Array:
		for _, x := range v.Arr.V {
			if !fn(x, true) {
				return
			}
		}
	default:
		fn(v, false)
	}
}

// eachKept is each over columns that are kept; false where fn ended it.
func (c *ctx) eachKept(ks []*column, a Area, fn func(x Value, fromRef bool) bool) bool {
	c.e.tick(a.Rows() * a.Cols() / 8)
	odd, _ := oddest(ks, a)
	for r := a.R1; r <= a.R2; r++ {
		for _, k := range ks {
			v := k.v[r-k.r1]
			if odd > 0 && unknownValue(v) {
				c.fail(v)
			}
			if !fn(v, true) {
				return false
			}
		}
	}
	return true
}

// ---- operators ----

func (c *ctx) lift1(v Value, fn func(Value) Value) Value {
	if c.lifts(v) {
		a := c.spread(v)
		out := c.newArr(a.Rows, a.Cols)
		c.e.tick(len(a.V) / 4)
		for i, x := range a.V {
			if out.V[i] = unfollowedSpan; !isSpan(x) {
				out.V[i] = fn(x)
			}
		}
		return arrOf(tailed(out, a.Full))
	}
	v = c.scalar(v)
	if v.Kind == Error {
		return v
	}
	return fn(v)
}

// lift2 applies fn element by element: in an array evaluation, arrays and
// ranges broadcast against each other (a single row or column stretches;
// where one is short, #N/A); otherwise both sides are single values.
func (c *ctx) lift2(a, b Value, fn func(x, y Value) Value) Value {
	if !c.arr && !c.named {
		// =SUM(A1:A3*{1;2;3}), no array formula, takes one cell of the range.
		if a.Kind == Ref {
			a = c.scalar(a)
		}
		if b.Kind == Ref {
			b = c.scalar(b)
		}
	}
	if c.lifts(a) || c.lifts(b) {
		x, y := c.spread(a), c.spread(b)
		full, ok := c.align(&x, &y)
		if !ok {
			return c.unfollowed()
		}
		rows, cols := max(x.Rows, y.Rows), max(x.Cols, y.Cols)
		out := c.newArr(rows, cols)
		for i := 0; i < rows; i++ {
			c.e.tick(cols/4 + i&3/3)
			for j := 0; j < cols; j++ {
				out.V[i*cols+j] = fn(pick(x, i, j), pick(y, i, j))
			}
		}
		return arrOf(tailed(out, full))
	}
	return fn(c.scalar(a), c.scalar(b))
}

// pick is the value of a broadcast array at (i, j).
func pick(a *Arr, i, j int) Value {
	if a.Rows == 1 {
		i = 0
	}
	if a.Cols == 1 {
		j = 0
	}
	if i >= a.Rows || j >= a.Cols {
		return errv(ErrNA)
	}
	return a.At(i, j)
}

func (c *ctx) binary(op string, a, b Value) Value {
	return c.lift2(a, b, func(x, y Value) Value {
		// Array expressions can make millions of these calls. With numbers we
		// need only two floats, with a product of predicates just two bits.
		if !c.e.Plain {
			if x.Kind == Number && y.Kind == Number {
				switch op {
				case "=", "<>", "<", ">", "<=", ">=":
					return comparison(op, cmpFloat(x.Num, y.Num))
				case "+", "-", "*", "/", "^":
					return arithmetic(op, x.Num, y.Num)
				}
			}
			if x.Kind == Bool && y.Kind == Bool && op == "*" {
				return num(b2f(x.Bool && y.Bool))
			}
		}
		return c.known(c.binop(op, x, y))
	})
}

func (c *ctx) binop(op string, x, y Value) Value {
	if isSpan(x) || isSpan(y) {
		return c.spanOp(op, x, y)
	}
	switch op {
	case "&":
		if x.Kind == Error {
			return x
		}
		if y.Kind == Error {
			return y
		}
		s, err := toText(x)
		if err != nil {
			return *err
		}
		t, err := toText(y)
		if err != nil {
			return *err
		}
		return fromNumber(cutText(s+t, "&"), x, y)
	case "=", "<>", "<", ">", "<=", ">=":
		if x.Kind == Error {
			return x
		}
		if y.Kind == Error {
			return y
		}
		r, sure := c.e.texts.compare(x, y)
		if sure == uncertain || sure == differing && op != "=" && op != "<>" {
			return languageOrder(x.Str, y.Str)
		}
		return comparison(op, r)
	}
	p, err := toNumber(x)
	if err != nil {
		return *err
	}
	q, err := toNumber(y)
	if err != nil {
		return *err
	}
	return arithmetic(op, p, q)
}

func comparison(op string, r int) Value {
	switch op {
	case "=":
		return boolean(r == 0)
	case "<>":
		return boolean(r != 0)
	case "<":
		return boolean(r < 0)
	case ">":
		return boolean(r > 0)
	case "<=":
		return boolean(r <= 0)
	}
	return boolean(r >= 0)
}

func arithmetic(op string, p, q float64) Value {
	switch op {
	case "+":
		return num(p + q)
	case "-":
		return num(p - q)
	case "*":
		return num(flush(p * q))
	case "/":
		if q == 0 {
			return errv(ErrDiv0)
		}
		return num(flush(p / q))
	case "^":
		return excelPow(p, q)
	}
	return errv(ErrValue)
}

// lastSum is a + or - that is the last step of a formula, where Excel turns
// a tiny remainder into 0 (see nearZero): =0.1+0.2-0.3 is 0. It does so
// nowhere else, not even in parentheses: =(0.1+0.2-0.3), =0.1+0.2-0.3=0 and
// =ABS(0.1+0.2-0.3) all see 5.55E-17.
func (c *ctx) lastSum(op string, x, y Value) Value {
	if isSpan(x) || isSpan(y) {
		return c.spanOp(op, x, y)
	}
	p, err := toNumber(x)
	if err != nil {
		return *err
	}
	q, err := toNumber(y)
	if err != nil {
		return *err
	}
	if op == "-" {
		q = -q
	}
	return num(nearZero(p, q))
}

// NearZero is nearZero, for a sum added up elsewhere: its last step.
func NearZero(p, q float64) float64 { return nearZero(p, q) }

// nearZero adds, and gives 0 for a sum that lost nearly all of its terms'
// digits: one whose binary exponent is 50 or more below that of the larger
// term. =1-(1-2^-50) is 0 and =1-(1-2^-49) is 1.78E-15; =1000-(1000-2^-41)
// is 0 and =1000-(1000-2^-40) is 9.09E-13, at less than 1E-15 of 1000: the
// bar is in binary, not a share of the terms.
func nearZero(p, q float64) float64 {
	s := p + q
	if s == 0 || math.IsInf(s, 0) || math.IsNaN(s) {
		return s
	}
	if math.Ilogb(s) <= math.Ilogb(math.Max(math.Abs(p), math.Abs(q)))-50 {
		return 0
	}
	return s
}

// rangeOp is A1:B2 between references (or functions giving them): the
// smallest area holding both.
func (c *ctx) rangeOp(a, b Value) Value {
	if a.Kind == Error {
		return a
	}
	if b.Kind == Error {
		return b
	}
	if a.Kind != Ref || b.Kind != Ref || len(a.Ref.Areas) != 1 || len(b.Ref.Areas) != 1 {
		return errv(ErrValue)
	}
	if !strings.EqualFold(a.Ref.Sheet, b.Ref.Sheet) {
		return errv(ErrValue)
	}
	x, y := a.Ref.Areas[0], b.Ref.Areas[0]
	ar := Area{min(x.R1, y.R1), min(x.C1, y.C1), max(x.R2, y.R2), max(x.C2, y.C2)}
	return Value{Kind: Ref, Ref: &RefV{Sheet: a.Ref.Sheet, Areas: []Area{ar}}}
}

// intersect is the space operator: the cells two references share.
func (c *ctx) intersect(a, b Value) Value {
	if a.Kind == Error {
		return a
	}
	if b.Kind == Error {
		return b
	}
	if a.Kind != Ref || b.Kind != Ref || !strings.EqualFold(a.Ref.Sheet, b.Ref.Sheet) {
		return errv(ErrValue)
	}
	var out []Area
	for _, x := range a.Ref.Areas {
		for _, y := range b.Ref.Areas {
			ar := Area{max(x.R1, y.R1), max(x.C1, y.C1), min(x.R2, y.R2), min(x.C2, y.C2)}
			if ar.R1 <= ar.R2 && ar.C1 <= ar.C2 {
				c.e.space.reserve(1, 1)
				out = append(out, ar)
			}
		}
	}
	if len(out) == 0 {
		return errv(ErrNull)
	}
	return Value{Kind: Ref, Ref: &RefV{Sheet: a.Ref.Sheet, Areas: out}}
}

func floorDiv(a, b int) int {
	q := a / b
	if (a%b != 0) && ((a < 0) != (b < 0)) {
		q--
	}
	return q
}

// refs tells whether an array holds references.
func refs(a *Arr) bool {
	for _, x := range a.V {
		if x.Kind == Ref {
			return true
		}
	}
	return false
}
