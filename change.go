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

// Changed tells whether the workbook is another one now.
func (c *Change) Changed() bool { return c.After != c.Before }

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
// with what they held already, in the order of the sheets. A cell that only went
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
	back := c.Way.Back()
	var out []Area
	for i := range after.Sheets {
		name := after.Sheets[i].Name
		was, ok := back.To(Place{Sheet: name})
		if !ok {
			continue
		}
		used := after.Styles(name).Used()
		if !c.Way.Moves() { // cells cleared may be gone from the file
			used = used.Union(before.Styles(was.Sheet).Used())
		}
		var rows []Area
		for row := used.R1; row <= used.R2; row++ {
			from := 0
			for col := used.C1; col <= used.C2+1; col++ {
				other := false
				if col <= used.C2 {
					at, ok := Place{name, row, col}, true
					if c.Way.Moves() {
						at, ok = back.To(at)
					}
					other = ok && after.LookAt(name, row, col) != before.LookAt(cmp.Or(at.Sheet, name), at.Row, at.Col)
				}
				switch {
				case other && from == 0:
					from = col
				case !other && from > 0:
					rows = append(rows, Area{name, row, from, row, col - 1})
					from = 0
				}
			}
		}
		out = append(out, joined(rows)...)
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
	written := c.run.Written()
	back, moves := c.Way.Back(), c.Way.Moves()
	sorted := map[string]bool{} // sheets where rows were: one that stayed is no change either
	for _, sh := range after.Sheets {
		sorted[sh.Name] = slices.ContainsFunc(c.Way.steps, func(s step) bool {
			return s.Sorted != nil && strings.EqualFold(s.Sorted.Area.Sheet, sh.Name)
		})
	}
	var out []CellChange
	look := func(sh, old *grid.Sheet, p, was Place) {
		var a, b *grid.Cell
		if sh != nil {
			a = sh.At(p.Row, p.Col)
		}
		if old != nil {
			b = old.At(was.Row, was.Col)
		}
		wrote := written[xlsx.CellAt{Sheet: strings.ToLower(p.Sheet), Row: p.Row, Col: p.Col}]
		if (a == nil || a.IsEmpty()) && (b == nil || b.IsEmpty()) && !wrote {
			return
		}
		if a != nil && b != nil && !wrote && !a.Pending && same(a, b) {
			return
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
			return // its formula follows what it reads
		case moves && (was != p || sorted[p.Sheet]) && followed(ch):
			return // it went with its row, or was cut and pasted
		}
		out = append(out, ch)
	}
	for _, sh := range after.Sheets {
		first := len(out)
		var old *grid.Sheet
		if at, ok := back.To(Place{Sheet: sh.Name}); ok {
			old = before.Sheet(at.Sheet)
		}
		if !moves && old != nil {
			for row := 1; row <= max(sh.Rows(), old.Rows()); row++ {
				if sh.SharesRow(old, row) && !sh.RowPending(row) && !c.run.WroteRow(sh.Name, row) {
					continue
				}
				for col := 1; col <= max(sh.RowLen(row), old.RowLen(row)); col++ {
					p := Place{sh.Name, row, col}
					look(sh, old, p, p)
				}
			}
			continue
		}
		for row := 1; row <= sh.Rows(); row++ {
			for col := 1; col <= sh.RowLen(row); col++ {
				p := Place{sh.Name, row, col}
				was, ok := back.To(p)
				if !ok {
					look(sh, nil, p, Place{})
					continue
				}
				look(sh, before.Sheet(was.Sheet), p, was)
			}
		}
		// Those past the end of its rows now: cleared, or left behind empty.
		for _, old := range before.Sheets {
			if !moves {
				break
			}
			for row := 1; row <= old.Rows(); row++ {
				for col := 1; col <= old.RowLen(row); col++ {
					was := Place{old.Name, row, col}
					if p, ok := c.Way.To(was); ok && p.Sheet == sh.Name && p.Col > sh.RowLen(p.Row) {
						look(sh, old, p, was)
					}
				}
			}
		}
		slices.SortFunc(out[first:], func(a, b CellChange) int {
			return cmp.Or(a.Place.Row-b.Place.Row, a.Place.Col-b.Place.Col)
		})
	}
	return out
}

func same(a, b *grid.Cell) bool {
	return a.Kind == b.Kind && a.Pending == b.Pending && a.Num == b.Num && a.Bool == b.Bool && a.Text == b.Text && a.Formula == b.Formula
}

// followed tells whether a cell's formula is the one it had, where it is now.
func followed(c CellChange) bool {
	return c.Before.Formula == c.After.Formula ||
		formula.Unmarked(formula.Shift(strings.TrimPrefix(c.Before.Formula, "="), c.Place.Row-c.Was.Row, c.Place.Col-c.Was.Col)) == strings.TrimPrefix(c.After.Formula, "=")
}
