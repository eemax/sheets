package sheets

import (
	"cmp"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A Change is what a Run did.
type Change struct {
	// Before is the workbook the commands ran on, and After the one they left:
	// the same one when they only read.
	Before, After *Workbook
	// Commands are those that were run; of a change made Again as they were
	// there, where one may have become several.
	Commands []Command
	// Said is what each command answered, in turn.
	Said []Said
	// Way tells where every cell went.
	Way Way
	// Note says what was wrong with the file before, and was put right; "" as
	// a rule.
	Note string

	run   *cli.HeldRun
	once  fault.Once
	cells []CellChange

	along *Way // made Again: from where it was first made
	left  fault.Once
	empty []Fix
}

// Said is what a command printed. Problems is set by those that check a
// workbook (check, lint, diff) when they found something: where the command
// line exits with 1.
type Said struct {
	Text     string
	Problems bool
	// Files are those the command wrote beside the workbook, by the name it was
	// given for them: a drawing (render -o), another format (convert), a receipt.
	Files map[string][]byte
	// Fixes are what Text suggests to do, where it does.
	Fixes []Fix
}

// A Fix is something a command left as it is, and the commands that see to it:
// a look that a conditional format paints over, a new row without the looks of
// those beside it. They run on the workbook the change left.
type Fix struct {
	What     string
	Commands []Command
}

func fixes(some []cli.Offer) (out []Fix) {
	for _, o := range some {
		f := Fix{What: o.What}
		for _, s := range o.Steps {
			f.Commands = append(f.Commands, Command{Words: s.Args})
		}
		out = append(out, f)
	}
	return out
}

// Changed tells whether the workbook is another one now. See UndoStep for
// edits that move empty cells but leave the file alone.
func (c *Change) Changed() bool { return c.After != c.Before }

// UndoStep tells whether there is something to undo: a new workbook version
// or a move of cells. Deleting an empty column beyond the last used one can
// leave Changed false but still move a place a program is keeping, or one a
// later edit will write. A read, a dry run or clearing an already empty cell
// makes no step. A program keeping a History calls Then for the steps it wants.
func (c *Change) UndoStep() bool { return c.Changed() || c.Way.Moves() }

// Report is what the command line says after a change: the values that moved,
// new errors and unknown results, features lost, what is left to finish, each
// with the command that does it. It compares the two files, so it takes longer
// than the change itself did; "" when nothing changed.
func (c *Change) Report() (out string) {
	defer c.After.met(nil)
	out, err := c.run.Report()
	if err != nil { // out says so
		c.After.keep(fmt.Errorf("%s: %w", c.After.name, err))
	}
	for _, f := range c.leftEmpty() {
		out += "to finish: " + f.What + ": " + f.Commands[0].String() + "\n"
	}
	return out
}

// ToFinish is what the Report says is left to finish, with the commands for it.
func (c *Change) ToFinish() (fs []Fix) {
	defer c.After.met(nil)
	left, err := c.run.Left()
	must(err)
	return append(fixes(left), c.leftEmpty()...)
}

// A CellChange is a cell that is not as it was.
type CellChange struct {
	Place Place // where it is now
	Was   Place // where it stood before; the zero Place for one that was not there
	// Before and After are what it held and holds: Before is empty for a cell
	// that was not there.
	Before, After Cell
	// Written: a command wrote it. Else its formula gives another result, as
	// cells it reads changed.
	Written bool
}

// Cells lists the cells that hold something else than before, and those written
// with what they held already, in the order of the sheets. One that was empty and is
// is not among them, whatever was written there. A cell that only went
// elsewhere, or whose formula only follows cells that did, is not among them: Way
// tells of those.
func (c *Change) Cells() []CellChange {
	defer c.After.met(nil)
	c.once.Do(func() {
		if c.Changed() {
			c.cells = c.compare()
		}
	})
	return c.cells
}

// Reads are the cells that the formulas the commands wrote read, where they
// stand now: what the change stands on. all is false when some may read others
// too (see Workbook.Reads).
func (c *Change) Reads() (areas []Area, all bool) {
	defer c.After.met(func() { all = false })
	all = true
	for _, cell := range c.Cells() {
		if cell.Written && cell.After.Formula != "" {
			as, whole := c.After.Reads(cell.Place)
			areas, all = append(areas, as...), all && whole
		}
	}
	return joined(areas), all
}

// Restyled are the cells, where they stand now, that look otherwise of
// themselves (see View.Look) than they did before: another font, fill, line,
// number format. New rows and columns are not among them, nor what a conditional
// format paints: View.Rules has those.
func (c *Change) Restyled() (areas []Area) {
	defer c.After.met(nil)
	if !c.Changed() || c.Before.state == nil || c.After.kind != "xlsx" {
		return nil
	}
	before, err := c.Before.state.Sight()
	if err != nil {
		must(err)
		return nil
	}
	after, err := c.After.state.Sight()
	if err != nil {
		must(err)
		return nil
	}
	var out []Area
	for i := range after.Sheets {
		name, back := after.Sheets[i].Name, c.Way.Back()
		was, ok := back.To(Place{Sheet: name})
		if !ok {
			continue
		}
		used := after.Styles(name).Used()
		if !c.Way.Moves() { // cells cleared may be gone from the file
			used, back = used.Union(before.Styles(was.Sheet).Used()), Way{}
		}
		out = append(out, joined(restyled(before, after, back, name, used))...)
	}
	return out
}

func (c *Change) compare() []CellChange {
	before, err := c.Before.grid()
	if err != nil {
		must(err)
		return nil
	}
	after, err := c.After.grid()
	if err != nil {
		must(err)
		return nil
	}
	wrote := c.run.Wrote() // known before it is asked side by side
	back, moves := c.Way.Back(), c.Way.Moves()
	sorted := map[string]bool{} // sheets where rows were: one that stayed is no change either
	for _, sh := range after.Sheets {
		sorted[sh.Name] = slices.ContainsFunc(c.Way.steps, func(s step) bool {
			return s.Sorted != nil && strings.EqualFold(s.Sorted.Area.Sheet, sh.Name)
		})
	}
	look := func(out []CellChange, sh, old *grid.Sheet, low string, p, was Place) []CellChange {
		var a, b *grid.Cell
		if sh != nil {
			a = sh.At(p.Row, p.Col)
		}
		if old != nil {
			b = old.At(was.Row, was.Col)
		}
		wrote := wrote.Has(low, p.Row, p.Col)
		if (a == nil || a.IsEmpty()) && (b == nil || b.IsEmpty()) {
			return out // written or not: how far a row goes in memory is no change
		}
		if a != nil && b != nil && !wrote && !a.Pending && same(a, b) {
			return out
		}
		ch := CellChange{Place: p, Was: was, Written: wrote}
		if old != nil {
			ch.Before = c.Before.cellAt(before, old, was.Row, was.Col)
		}
		if sh != nil {
			ch.After = c.After.cellAt(after, sh, p.Row, p.Col)
		}
		alike := ch.Before.Kind == ch.After.Kind && ch.Before.Unknown == ch.After.Unknown && xlsx.SameResult(ch.Before.grid(), ch.After.grid())
		switch {
		case !alike || a == nil || b == nil:
		case !wrote:
			return out // its formula follows what it reads
		case moves && (was != p || sorted[p.Sheet]) && followed(ch):
			return out // it went with its row, or was cut and pasted
		}
		return append(out, ch)
	}
	var left []cellPair
	if moves {
		left = c.leftBehind(before, after, c.Way)
	}
	var all [][]CellChange
	for _, sh := range after.Sheets {
		low := strings.ToLower(sh.Name)
		var old *grid.Sheet
		if at, ok := back.To(Place{Sheet: sh.Name}); ok {
			old = before.Sheet(at.Sheet)
		}
		if !moves && old != nil {
			all = append(all, inLots(max(sh.Rows(), old.Rows()), func(out []CellChange, i int) []CellChange {
				row := i + 1
				if sh.SharesRow(old, row) && !sh.RowPending(row) && !wrote.HasRow(low, row) {
					return out
				}
				for col := 1; col <= max(sh.RowLen(row), old.RowLen(row)); col++ {
					p := Place{sh.Name, row, col}
					out = look(out, sh, old, low, p, p)
				}
				return out
			}))
			continue
		}
		pairs := c.unlike(before, sh, back)
		// Those past the end of its rows now: cleared, or left behind empty.
		for _, x := range left {
			if x.now.Sheet == sh.Name {
				pairs = append(pairs, x)
			}
		}
		inOrder := func(a, b cellPair) int { return cmp.Or(a.now.Row-b.now.Row, a.now.Col-b.now.Col) }
		if !slices.IsSortedFunc(pairs, inOrder) {
			slices.SortStableFunc(pairs, inOrder)
		}
		all = append(all, inLots(len(pairs), func(out []CellChange, i int) []CellChange {
			x := pairs[i]
			var old *grid.Sheet
			if x.was != (Place{}) {
				old = before.Sheet(x.was.Sheet)
			}
			return look(out, sh, old, low, x.now, x.was)
		}))
	}
	return slices.Concat(all...)
}

func same(a, b *grid.Cell) bool {
	return a.Kind == b.Kind && a.Pending == b.Pending && a.Num == b.Num && a.Bool == b.Bool && a.Text == b.Text && a.Formula == b.Formula
}

// followed tells whether a cell's formula is the one it had, where it is now.
func followed(c CellChange) bool {
	return c.Before.Formula == c.After.Formula ||
		formula.Unmarked(formula.Shift(strings.TrimPrefix(c.Before.Formula, "="), c.Place.Row-c.Was.Row, c.Place.Col-c.Was.Col)) == strings.TrimPrefix(c.After.Formula, "=")
}
