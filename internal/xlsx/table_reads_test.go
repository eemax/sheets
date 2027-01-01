package xlsx

import (
	"path/filepath"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Begin with trusted, stored answers: a missing answer would be computed
// even if the edit never reached the formula.
func namedTableReaders(t *testing.T) string {
	t.Helper()
	file := filepath.Join(t.TempDir(), "goods.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetSheetName("Sheet1", "Data"))
	_, err := f.NewSheet("Out")
	must(t, err)
	for i, row := range [][]any{{"Item", "Qty"}, {"Tea", 2}, {"Coffee", 3}} {
		must(t, f.SetSheetRow("Data", grid.CellName(i+1, 1), &row))
	}
	must(t, f.AddTable("Data", &excelize.Table{Name: "Goods", Range: "A1:B3"}))
	must(t, f.SetDefinedName(&excelize.DefinedName{Name: "Amounts", RefersTo: "Goods[Qty]"}))
	must(t, f.SetDefinedName(&excelize.DefinedName{Name: "UnitsSold", RefersTo: "SUM(amounts)"}))
	for i, text := range []string{"SUM(Amounts)", "A1*100", "IFERROR(UnitsSold,0)", "C1*10"} {
		must(t, f.SetCellFormula("Out", grid.CellName(1, i+1), text))
	}
	must(t, f.SaveAs(file))
	edit(t, file, func(e *Editor) error {
		e.allow(time.Hour)
		return e.Set("Data", 2, 2, input.Parse("2", false))
	}).Close()
	for cell, want := range map[string]string{"A1": "5", "B1": "500", "C1": "5", "D1": "50"} {
		if got := stored(t, file, summaryPart, cell); got != want {
			t.Fatalf("before: Out!%s holds %q, want %q", cell, got, want)
		}
	}
	return file
}

type tableReadEditor interface {
	bothEditor
	tableColumnEditor
	ResizeTable(string, grid.Range) (TableChange, error)
	Effects() []Effects
	allow(time.Duration)
	Close() error
}

func TestNamedTableColumnGone(t *testing.T) {
	start := namedTableReaders(t)
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, op := range []string{"column", "table column", "resize"} {
			t.Run(op, func(t *testing.T) {
				file := copyOfFile(t, start)
				e := open(file).(tableReadEditor)
				defer e.Close()
				e.allow(time.Hour)
				var err error
				switch op {
				case "column":
					err = e.DeleteCols("Data", 2, 2)
				case "table column":
					_, err = e.DeleteTableColumn("Goods", "Qty")
				case "resize":
					_, err = e.ResizeTable("Goods", grid.Range{R1: 1, C1: 1, R2: 3, C2: 1})
				}
				must(t, err)
				must(t, e.Save(false))
				reached := map[string]bool{}
				for _, effect := range e.Effects() {
					for _, c := range effect.Results {
						if c.Sheet == "Out" && c.Reached && c.Was && c.Now {
							reached[grid.CellName(c.Row, c.Col)] = true
						}
					}
				}
				for cell, want := range map[string]string{"A1": "#REF!", "B1": "#REF!", "C1": "0", "D1": "0"} {
					if got := stored(t, file, summaryPart, cell); got != want || !reached[cell] {
						t.Errorf("Out!%s holds %q, want %q; reported: %v", cell, got, want, reached[cell])
					}
				}
			})
		}
	})
}

// Keeping the old rows out of the table walk must not hide an ordinary
// write to one of them, or the new row, from either editor.
func TestTableAppendAndWrite(t *testing.T) {
	start := namedTableReaders(t)
	edit(t, start, func(e *Editor) error {
		e.allow(time.Hour)
		_, err := e.AddTableColumn("Goods", "Double", "", "=[@Qty]*2")
		return err
	}).Close()
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := copyOfFile(t, start)
		e := open(file).(tableReadEditor)
		defer e.Close()
		e.allow(time.Hour)
		must(t, e.Set("Data", 4, 2, input.Parse("7", false)))
		must(t, e.Set("Data", 2, 2, input.Parse("8", false)))
		must(t, e.Save(false))
		var res *calcResult
		switch ed := e.(type) {
		case *Editor:
			res = ed.res
		case *Auto:
			if !ed.Streaming() {
				t.Fatal("append left the streaming editor")
			}
			res = ed.s.res
		}
		if _, recomputed := res.results["data"]["C3"]; recomputed {
			t.Error("recomputed the unchanged row")
		}
		for cell, want := range map[string]string{"C2": "16", "C3": "6", "C4": "14"} {
			if got := stored(t, file, dataPart, cell); got != want {
				t.Errorf("Data!%s holds %q, want %q", cell, got, want)
			}
		}
		if got := stored(t, file, summaryPart, "A1"); got != "18" {
			t.Errorf("Out!A1 holds %q, want 18", got)
		}
	})
}

func TestTableRowChanges(t *testing.T) {
	sh := grid.NewSheet("Data")
	sh.Tables = []grid.NamedTable{{Name: "Goods", Range: grid.Range{R1: 1, C1: 1, R2: 6, C2: 3},
		Columns: []string{"Qty", "Price", "Result"}}}
	wb := &grid.Workbook{Sheets: []*grid.Sheet{sh}}
	st := calcState{rs: wbResolver(wb), formulas: &formulas{}}
	// One more column and a totals row instead of the last data row.
	now := &st.rs.tables[0]
	now.columns = []string{"Qty", "Price", "Result", "Extra"}
	now.ref.C2++
	now.totals++
	for i, text := range []string{"Goods[@Qty]", "COLUMNS(Goods[#This Row])", "Goods[@Extra]", "Goods[@Qty]", "Goods[@Qty]"} {
		st.formulas.add(&formulaAt{sheet: "Data", row: i + 2, col: 3, text: text})
	}
	st.rereadTables(wb)
	for row, want := range map[int]bool{2: false, 3: true, 4: true, 5: false, 6: true} {
		if st.recompute[keyOf("Data", row, 3)] != want {
			t.Errorf("C%d: want recompute=%v", row, want)
		}
	}
}

// Count the formulas the table edit sends for calculation, not seconds.
// An append to three calculated columns should reach their new row and
// the whole-column readers, however many rows are already there.
func TestTableAppendGrowth(t *testing.T) {
	for _, last := range []int{100, 10000} {
		sh := grid.NewSheet("Data")
		sh.Tables = []grid.NamedTable{{Name: "Goods", Range: grid.Range{R1: 1, C1: 1, R2: last, C2: 4},
			Columns: []string{"Qty", "Double", "Triple", "Both"}}}
		wb := &grid.Workbook{Sheets: []*grid.Sheet{sh}, Names: []grid.DefinedName{{Name: "Amounts", Ref: "Goods[Qty]"}}}
		st := calcState{rs: wbResolver(wb), formulas: &formulas{}}
		st.rs.tables[0].ref.R2++
		add := func(r, c int, text string) {
			st.formulas.add(&formulaAt{sheet: "Data", row: r, col: c, text: text})
		}
		for row := 2; row <= last+1; row++ {
			if row < 3 || row > 6 {
				add(row, 2, "[@Qty]*2")
			}
			add(row, 3, "Goods[[#This Row],[Qty]]*3")
			add(row, 4, "SUM([[#This Row],Double],Goods[@Triple])")
		}
		add(3, 2, "[@Qty]/SUM(Goods[Qty])")
		add(4, 2, "[@Qty]/SUM(Amounts)")
		add(5, 2, "[@Qty]+ROWS(Goods)")
		add(6, 2, `[@Qty]+SUM(INDIRECT("Goods[Qty]"))`)
		add(1, 5, "ROWS(Goods[Qty])")
		st.rereadTables(wb)
		want := [][2]int{{last + 1, 2}, {last + 1, 3}, {last + 1, 4}, {3, 2}, {4, 2}, {5, 2}, {6, 2}, {1, 5}}
		if len(st.recompute) != len(want) {
			t.Errorf("appending at %d reached %d formulas, want %d", last+1, len(st.recompute), len(want))
		}
		for _, cell := range want {
			if !st.recompute[keyOf("Data", cell[0], cell[1])] {
				t.Errorf("missed %s", grid.CellName(cell[0], cell[1]))
			}
		}
	}
}
