package xlsx

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Compare both parts, including the drawing anchors, run formatting and
// author numbers, with the single-note calls the editor made before.
func TestNotesTogetherAsOneAtATime(t *testing.T) {
	file := writeBook(t, [][]string{{"Key", "Value"}, {"2", "x"}, {"1", "y"}})
	run := func(together bool) []byte {
		e, err := OpenEditor(file, false)
		must(t, err)
		defer e.Close()
		const sheet = "Data"
		f := e.f.beside()
		must(t, f.SetRowHeight(sheet, 4, 36))
		for i := range 58 {
			row := 1 + (i*11)%19
			cell := grid.CellName(row, 2)
			text := fmt.Sprintf("text & <value> %d", i)
			author := []string{"", "Sam", "sam", "A & B", strings.Repeat("ä", 260)}[i%5]
			if i%7 == 3 {
				text = ""
			}
			if together {
				must(t, e.SetNote(sheet, row, 2, text, author))
			} else {
				cs, err := f.GetComments(sheet)
				must(t, err)
				for _, c := range cs {
					if c.Cell == cell {
						must(t, f.DeleteComment(sheet, cell))
					}
				}
				if text != "" {
					w, h := noteSize(text)
					must(t, f.AddComment(sheet, excelize.Comment{Cell: cell, Author: author, Text: text, Width: w, Height: h}))
				}
				e.patches.notesChanged[sheet] = true
			}
			if i%6 == 0 {
				rich := excelize.Comment{Cell: grid.CellName(i+1, 3), Author: author, Width: 120, Height: 80, Paragraph: []excelize.RichTextRun{{Text: text, Font: &excelize.Font{Bold: true}}, {Text: " and more"}}}
				if together {
					must(t, e.addHeldNote(sheet, heldNote{i + 1, 3, rich}))
				} else {
					must(t, f.AddComment(sheet, rich))
				}
			}
			if i == 28 {
				if together && (e.f.notes[sheet] == nil || e.f.notes[sheet].part == "") {
					t.Fatal("note parts not indexed")
				}
				_, err := e.Render()
				must(t, err)
			}
		}
		b, err := e.Render()
		must(t, err)
		return b
	}
	want, got := run(false), run(true)
	for _, part := range []string{"xl/comments1.xml", "xl/drawings/vmlDrawing1.vml"} {
		if a, b := partOf(t, want, part), partOf(t, got, part); a != b || a == "" {
			t.Errorf("%s differs: %s", part, firstApart(a, b))
		}
	}
}

func TestNotesThroughRanges(t *testing.T) {
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		f := excelize.NewFile()
		for i := 1; i <= 12; i++ {
			must(t, f.SetCellInt("Sheet1", grid.CellName(i, 1), int64(13-i)))
			must(t, f.AddComment("Sheet1", excelize.Comment{Cell: grid.CellName(i, 2), Author: fmt.Sprint(i), Paragraph: []excelize.RichTextRun{{Text: "Item ", Font: &excelize.Font{Bold: true}}, {Text: fmt.Sprint(i)}}}))
		}
		must(t, f.SaveAs(file))
		must(t, f.Close())
		edit := func(fn func(bothEditor) error) {
			e := open(file)
			must(t, fn(e))
			must(t, e.Save(false))
		}
		edit(func(e bothEditor) error {
			_, err := e.SortRange("Sheet1", rng("A1:B12"), []SortKey{{Col: 1}})
			return err
		})
		edit(func(e bothEditor) error {
			_, err := e.MoveRange("Sheet1", rng("A1:B12"), "Sheet1", rng("C4"))
			return err
		})
		edit(func(e bothEditor) error {
			_, err := e.ClearRange("Sheet1", rng("D7:D12"), ClearWhat{Notes: true})
			return err
		})
		data, err := os.ReadFile(file)
		must(t, err)
		if got := strings.Count(partOf(t, data, "xl/drawings/vmlDrawing1.vml"), `ObjectType="Note"`); got != 6 {
			t.Fatalf("%d shapes", got)
		}
		f, err = excelize.OpenFile(file)
		must(t, err)
		defer f.Close()
		cs, err := f.GetComments("Sheet1")
		must(t, err)
		if len(cs) != 6 {
			t.Fatalf("%d notes", len(cs))
		}
		for _, c := range cs {
			r, col, ok := grid.ParseCell(c.Cell)
			if !ok || col != 4 || r < 4 || r > 15 || r >= 7 && r <= 12 || c.Author != fmt.Sprint(16-r) || len(c.Paragraph) != 2 || c.Paragraph[0].Font == nil || !c.Paragraph[0].Font.Bold || c.Paragraph[1].Text != c.Author {
				t.Fatalf("wrong note: %+v", c)
			}
		}
	})
}
