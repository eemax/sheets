package fuzz

import (
	"bytes"
	"fmt"
	"math/rand/v2"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Structure sequences: edits of Excel tables, of names, and of rows, columns
// and cells next to styled ones. They start from a pool file the fuzzer
// styles first (dress: the pool's own files hold hardly a style), most from
// one with an Excel table, and mix the classes name, table-col and table-type
// with the ones that make new rows, columns and cells.
//
// They have seeds of their own (StructureFrom), so the sequences of every
// other seed, which known.txt lists, make the edits they always made.

// StructureFrom is the first index, in a run, of the structure sequences:
// sequence seed run*100000+i is one when i is at least this.
const StructureFrom = 50000

// structural tells whether a sequence is a structure sequence.
func structural(seed uint64) bool { return seed%100000 >= StructureFrom }

// structWeights are the classes of a structure sequence besides StructClasses.
var structWeights = []struct {
	Name   string
	Weight int
}{
	{"rows-insert", 14}, {"rows-delete", 5}, {"cols-insert", 10}, {"cols-delete", 6}, {"set", 8}, {"write", 6}, {"copy", 3}, {"move", 3},
	{"clear", 2}, {"sort", 2}, {"replace", 2}, {"sheet-rename", 1}, {"sheet-copy", 1}, {"do", 6}, {"script", 5},
}

func (g *gen) structClass(all bool) string {
	list := slices.Concat(StructClasses, structWeights)
	if g.makes {
		list = slices.Concat(MadeClasses, StructClasses, structWeights, moreCopies)
	}
	if !all {
		list = slices.DeleteFunc(list, func(c struct {
			Name   string
			Weight int
		}) bool {
			return slices.Contains([]string{"do", "script", "write", "append"}, c.Name)
		})
	}
	total := 0
	for _, c := range list {
		total += c.Weight
	}
	n := g.rng.IntN(total)
	for _, c := range list {
		if n -= c.Weight; n < 0 {
			return c.Name
		}
	}
	panic("unreachable")
}

// The names and the table columns structure edits make.
var (
	cellNames   = []string{"Tax_Rate", "VAT", "Prices", "_low", "Net.Total", "Köp", "Rate", "Units"}
	columnNames = []string{"Net", "Margin", "Unit price", "R&D", "Q1", "Större", "net"}
)

// pickTable picks an Excel table of the workbook, and its sheet; nil when it
// has none.
func (g *gen) pickTable() (*grid.Sheet, *grid.NamedTable) {
	type at struct {
		s *grid.Sheet
		t *grid.NamedTable
	}
	var all []at
	for _, s := range g.wb.Sheets {
		if g.wb.Sheet(s.Name) != s {
			continue
		}
		for i := range s.Tables {
			all = append(all, at{s, &s.Tables[i]})
		}
	}
	if len(all) == 0 {
		return nil, nil
	}
	a := pick(g, all)
	return a.s, a.t
}

// plainColumn tells whether a column's name can be written in a formula and on
// the command line with no escape.
var plainColumn = regexp.MustCompile(`^[\p{L}\p{N}& ]+$`)

// structEdit makes an edit of one of StructClasses.
func (g *gen) structEdit(e *Edit) {
	switch e.Class {
	case "name":
		g.nameEdit(e)
	case "table-col":
		_, t := g.pickTable()
		if t == nil {
			g.nameEdit(e)
			e.Class = "name"
			return
		}
		var cols []string
		for _, c := range t.Columns {
			if plainColumn.MatchString(c) && strings.TrimSpace(c) == c && !slices.Contains(g.gone, t.Name+"["+c+"]") {
				cols = append(cols, c)
			}
		}
		if len(cols) == 0 {
			cols = []string{"Item"}
		}
		if g.chance(0.3) {
			col := t.Name + "[" + pick(g, cols) + "]"
			e.Args = []string{"cols", "delete", FileArg, col}
			g.gone = append(g.gone, col)
			return
		}
		e.Args = []string{"cols", "insert", FileArg, t.Name + "[" + pick(g, columnNames) + "]"}
		if g.chance(0.6) {
			c := pick(g, cols)
			ref := "[@" + c + "]"
			if strings.ContainsAny(c, " &") {
				ref = "[@[" + c + "]]"
			}
			e.Args = append(e.Args, g.fill(pick(g, []string{
				`{ref}*2`, `{ref}&"!"`, `IF({ref}="","none",{ref})`, `SUM({t}[{c}])`, `{cell}*2`, `{cell}>3`, `COUNTIF({t}[{c}],{ref})`,
			}), t.Range.R1+1, map[string]string{"{ref}": ref, "{t}": t.Name, "{c}": c, "{cell}": grid.ColName(t.Range.C1+g.rng.IntN(t.Range.Cols())) + "{r}"}))
		}
		switch g.rng.IntN(3) {
		case 0: // at the end
		case 1:
			e.Args = append(e.Args, "--before", t.Columns[0])
		default:
			e.Args = append(e.Args, "--before", pick(g, cols))
		}
	case "append":
		g.appendEdit(e)
	case "range-type":
		if !g.belowEdit(e) {
			g.nameEdit(e)
			e.Class = "name"
		}
	case "table-type":
		s, t := g.pickTable()
		if t == nil {
			g.nameEdit(e)
			e.Class = "name"
			return
		}
		if g.chance(0.3) {
			// A header right of the table's, and perhaps cells under it.
			at := t.Range.C2 + 1
			e.Args = []string{"set", FileArg, cell(s, t.Range.R1, at), pick(g, columnNames)}
			for r := t.Range.R1 + 1; r <= t.Range.R2 && g.chance(0.5); r++ {
				e.Args = append(e.Args, cell(s, r, at), g.value(r, false))
			}
			if g.chance(0.2) {
				e.Args = append(e.Args, cell(s, t.Range.R1, at+1), pick(g, columnNames)+" 2")
			}
			return
		}
		// Rows right below it: whole ones, or some of their cells.
		first := t.Range.R2 + 1
		if g.batch || g.chance(0.4) {
			e.Args = []string{"set", FileArg}
			for r := first; r <= first+g.rng.IntN(3); r++ {
				for range 1 + g.rng.IntN(3) {
					e.Args = append(e.Args, cell(s, r, t.Range.C1+g.rng.IntN(t.Range.Cols())), g.rowValue(r))
				}
			}
			return
		}
		var b strings.Builder
		for r := first; r <= first+g.rng.IntN(3); r++ {
			var row []string
			for range t.Range.Cols() - g.rng.IntN(2) {
				v := g.rowValue(r)
				if g.chance(0.1) {
					v = ""
				}
				row = append(row, v)
			}
			b.WriteString(strings.Join(row, "\t") + "\n")
		}
		e.Args, e.Stdin = []string{"write", FileArg, cell(s, first, t.Range.C1), "--from", "tsv"}, b.String()
	}
}

// rowValue is what goes in a cell of a row typed below a table: mostly a value.
func (g *gen) rowValue(r int) string {
	if g.chance(0.8) {
		return pick(g, []string{"5", "12.5", "Apple", "2026-07-01", "1,200", "15%", "$9.50", "Acme Inc.", "0"})
	}
	return g.value(r, false)
}

// fill is a formula with its kind's marker (plain) and its places filled in: {r}
// is row.
func (g *gen) fill(f string, row int, with map[string]string) string {
	for k, v := range with {
		f = strings.ReplaceAll(f, k, v)
	}
	return `=IF(N("` + Plain + `")=0,` + strings.ReplaceAll(f, "{r}", strconv.Itoa(row)) + `)`
}

// nameEdit names cells, moves a name, renames or deletes one.
func (g *gen) nameEdit(e *Edit) {
	e.Args = []string{"name", FileArg}
	var own []string
	for _, n := range g.wb.Names {
		if n.Scope == "" {
			own = append(own, n.Name)
		}
	}
	s := g.sheet()
	n := g.rng.IntN(10)
	switch {
	case len(own) > 0 && n < 4:
		to := pick(g, cellNames)
		if g.chance(0.1) {
			to = pick(g, []string{"B12", "R1C1", "two words", "Q1", "c"}) // Excel takes none of these
		}
		e.Args = append(e.Args, "--rename", pick(g, own), to)
	case len(own) > 0 && n < 6:
		e.Args = append(e.Args, "--delete", pick(g, own))
		if g.chance(0.5) {
			e.Args = append(e.Args, "--force")
		}
	default:
		at := ref(s, g.area(s))
		name := pick(g, cellNames)
		if len(own) > 0 && g.chance(0.3) {
			name = pick(g, own)
		}
		e.Args = append(e.Args, at, name)
		if g.chance(0.1) {
			e.Args = append(e.Args, "--sheet", s.Name)
		}
	}
}

// nameFormula is a formula using a name of the workbook, "" when it has none.
func (g *gen) nameFormula(row int) string {
	var own []string
	for _, n := range g.wb.Names {
		if n.Scope == "" {
			own = append(own, n.Name)
		}
	}
	if len(own) == 0 {
		return ""
	}
	return g.fill(pick(g, []string{`SUM({n})*2`, `MAX({n},B{r})`, `COUNTIF({n},">3")`, `SUM({n})&" {n}"`}), row, map[string]string{"{n}": pick(g, own)})
}

// dress styles a workbook, by a seed: on each sheet a header, columns with
// number formats, fonts, fills and borders, some of them whole columns', a
// height, widths and rows banded by hand; cells past the data too. It is the
// same for the same bytes and seed.
func dress(data []byte, seed uint64) ([]byte, error) {
	wb, err := readBytes(data)
	if err != nil {
		return nil, err
	}
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		return nil, err
	}
	defer f.Close()
	rng := rand.New(rand.NewPCG(seed, 0xd4e55))
	chance := func(p float64) bool { return rng.Float64() < p }
	codes := []string{"", "", "0.00", "#,##0", `"$"#,##0.00`, "0%", "yyyy-mm-dd", "dd/mm/yyyy"}
	fills := []string{"", "", "FFF2CC", "DDEBF7"}
	line := []string{"", "", "left", "right", "top", "bottom", "left right top bottom", "top bottom"}
	style := func() (int, error) {
		st := &excelize.Style{}
		if c := codes[rng.IntN(len(codes))]; c != "" {
			st.CustomNumFmt = &c
		}
		if c := fills[rng.IntN(len(fills))]; c != "" {
			st.Fill = excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{c}}
		}
		if chance(0.4) {
			st.Font = &excelize.Font{Bold: chance(0.5), Italic: chance(0.3), Color: []string{"", "C00000"}[rng.IntN(2)], Family: "Calibri", Size: 11}
		}
		if chance(0.2) {
			st.Alignment = &excelize.Alignment{Horizontal: "center"}
		}
		for _, side := range strings.Fields(line[rng.IntN(len(line))]) {
			st.Border = append(st.Border, excelize.Border{Type: side, Color: "808080", Style: 1})
		}
		return f.NewStyle(st)
	}
	for _, s := range wb.Sheets {
		u := s.Used()
		if u.R2 < 1 {
			continue
		}
		over := func(r1, c1, r2, c2 int) error {
			id, err := style()
			if err != nil {
				return err
			}
			return f.SetCellStyle(s.Name, grid.CellName(r1, c1), grid.CellName(r2, c2), id)
		}
		for c := 1; c <= min(u.C2, 26)+1; c++ {
			name := grid.ColName(c)
			if chance(0.12) {
				id, err := style()
				if err != nil {
					return nil, err
				}
				if err := f.SetColStyle(s.Name, name, id); err != nil {
					return nil, err
				}
			} else if chance(0.6) {
				// The column's cells, sometimes past its data or short of it.
				if err := over(2, c, max(2, u.R2+rng.IntN(4)-2), c); err != nil {
					return nil, err
				}
			}
			if chance(0.15) {
				if err := f.SetColWidth(s.Name, name, name, float64(12+rng.IntN(12))); err != nil {
					return nil, err
				}
			}
		}
		if chance(0.7) {
			if err := over(1, 1, 1, u.C2); err != nil {
				return nil, err
			}
		}
		for r := 1; r <= u.R2; r++ {
			if chance(0.12) {
				if err := f.SetRowHeight(s.Name, r, float64(18+rng.IntN(20))); err != nil {
					return nil, err
				}
			}
			if chance(0.08) {
				if err := over(r, 1, r, u.C2); err != nil {
					return nil, err
				}
			}
		}
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

// Workbooks made for the structure sequences (testdata/structure): tableFile
// has Excel tables with calculated columns as XlsxWriter writes them (make.py),
// pastFile a table whose calculated column is an array formula, and one with
// cells beside it that formulas and a name read by whole columns, or by ranges
// longer than the table (make_past.py).
const (
	tableFile = "../structure/xlsxwriter-table.xlsx"
	pastFile  = "../structure/openpyxl-past.xlsx"
)

// structureStart picks a structure sequence's workbook: most often one of the
// pool with an Excel table, for one seed in ten tableFile and for one pastFile.
func structureStart(pool []Workbook, rng *rand.Rand, seed uint64) (Workbook, error) {
	wb := pool[rng.IntN(len(pool))]
	for range 6 {
		g, err := readBytes(wb.Data)
		if err != nil || slices.ContainsFunc(g.Sheets, func(s *grid.Sheet) bool { return len(s.Tables) > 0 }) {
			break
		}
		wb = pool[rng.IntN(len(pool))]
	}
	switch seed % 10 {
	case 2:
		wb = Workbook{Name: tableFile}
	case 7:
		wb = Workbook{Name: pastFile}
	}
	data, err := undressed(pool, wb.Name)
	if err != nil {
		return wb, err
	}
	data, err = dress(data, seed)
	return Workbook{wb.Name, data}, err
}

// undressed is a file structure sequences start from, before it is styled.
func undressed(pool []Workbook, name string) ([]byte, error) {
	if name == tableFile || name == pastFile {
		return os.ReadFile(filepath.Join("testdata", "pool", name))
	}
	for _, w := range pool {
		if w.Name == name {
			return w.Data, nil
		}
	}
	return nil, fmt.Errorf("workbook %s not in the pool", name)
}
