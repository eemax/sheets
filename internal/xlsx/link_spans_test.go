package xlsx

import (
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// A merged title and a separate link share a file but not a location.
// The local links span cells with values of their own.
func TestLinkSpans(t *testing.T) {
	data := made(t, false, func(f *excelize.File) {
		must(t, f.SetCellStr("Src", "A1", "Plan"))
		must(t, f.MergeCell("Src", "A1", "C1"))
		must(t, f.SetCellHyperLink("Src", "A1", "plan.xlsx", "External"))
		must(t, f.SetCellStr("Src", "D1", "red"))
		must(t, f.SetCellStr("Src", "E1", "blue"))
		must(t, f.SetCellInt("Src", "D2", 1))
		must(t, f.SetCellInt("Src", "E2", 3))
		must(t, f.SetCellInt("Src", "D3", 2))
	})
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
		return s[:strings.Index(s, "<hyperlinks>")] +
			`<hyperlinks><hyperlink ref="A1:C1" r:id="rId1" location="Data!B1" display="plan" tooltip="open"/>` +
			`<hyperlink ref="D1:E1" location="Rates!A1"/><hyperlink ref="D2:E3" location="Rates!A2"/>` +
			`<hyperlink ref="H1" r:id="rId1" location="Data!F1"/>` + s[strings.Index(s, "</hyperlinks>"):]
	})
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, op := range []string{"move", "overlap", "across", "tile", "fill", "sort", "overwrite", "clear", "values", "part", "land", "cut move", "cut fill", "split sort", "cut clear", "cut link"} {
			t.Run(op, func(t *testing.T) {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				must(t, os.WriteFile(file, data, 0600))
				e := open(file).(interface {
					payloadEditor
					SetLink(string, int, int, *grid.Link, string) error
				})
				defer e.Close()
				title, red, numbers := "A1:C1", "D1:E1", "D2:E3"
				var extra, rates []string
				var err error
				refuse := false
				switch op {
				case "move":
					_, err = e.MoveRange("Src", rng(title), "Src", rng("A20"))
					title = "A20:C20"
				case "overlap":
					_, err = e.MoveRange("Src", rng("A1:E1"), "Src", rng("B1"))
					title, red = "B1:D1", "E1:F1"
				case "across":
					_, err = e.MoveRange("Src", rng("A1:E3"), "Rates", rng("C3"))
					title, red, numbers = "", "", ""
					rates = []string{"C3:E3", "F3:G3", "F4:G5"}
				case "tile":
					_, err = e.CopyRange("Src", rng("A1:E3"), "Rates", rng("C3:G8"), CopyOptions{})
					rates = []string{"C3:E3", "F3:G3", "F4:G5", "C6:E6", "F6:G6", "F7:G8"}
				case "fill":
					_, err = e.Fill("Src", rng(title), FillOptions{Count: 3})
					extra = []string{"A2:C2", "A3:C3"}
				case "sort":
					_, err = e.SortRange("Src", rng("D1:E4"), []SortKey{{Col: 4}})
					red, numbers = "D3:E3", "D1:E2"
				case "overwrite":
					_, err = e.CopyRange("Src", rng("D1:F1"), "Src", rng("A1"), CopyOptions{})
					title, extra = "", []string{"A1:B1"}
				case "clear":
					_, err = e.ClearRange("Src", rng(title), ClearWhat{Links: true})
					title = ""
				case "values":
					_, err = e.CopyRange("Src", rng("E1"), "Src", rng("D2"), CopyOptions{Values: true})
				case "part":
					refuse = true
					_, err = e.MoveRange("Src", rng("E1"), "Src", rng("A5"))
				case "cut move":
					refuse = true
					_, err = e.MoveRange("Src", rng("H1"), "Src", rng("D1"))
				case "land":
					refuse = true
					_, err = e.CopyRange("Src", rng("H1"), "Src", rng("E1"), CopyOptions{})
				case "cut fill":
					refuse = true
					_, err = e.Fill("Src", rng(numbers), FillOptions{Count: 3})
				case "split sort":
					refuse = true
					_, err = e.SortRange("Src", rng(numbers), []SortKey{{Col: 4, Desc: true}})
				case "cut clear":
					refuse = true
					_, err = e.ClearRange("Src", rng("B1"), ClearWhat{Links: true})
				case "cut link":
					refuse = true
					err = e.SetLink("Src", 1, 5, nil, "")
				}
				if refuse {
					if err == nil || !strings.Contains(err.Error(), "hyperlink") || strings.Contains(err.Error(), "copy --values") {
						t.Errorf("expected guidance about the hyperlink, got %v", err)
					}
					return
				}
				must(t, err)
				must(t, e.Save(false))
				validPackage(t, file)
				got, err := os.ReadFile(file)
				must(t, err)
				wb, err := ReadBytes(got)
				must(t, err)
				for sheet, refs := range map[string][]string{"Src": append([]string{title, red, numbers, "H1"}, extra...), "Rates": rates} {
					sh := wb.Sheet(sheet)
					seen := 0
					for _, ref := range refs {
						if ref == "" {
							continue
						}
						seen++
						r := rng(ref)
						want := grid.Link{Row: r.R1, Col: r.C1, Span: r}
						switch {
						case ref == "H1":
							want.Span, want.URL, want.Location = grid.Range{}, "plan.xlsx", "Data!F1"
						case r.Cols() == 3:
							want.URL, want.Location, want.Display, want.Tooltip = "plan.xlsx", "Data!B1", "plan", "open"
							if !slices.Contains(sh.Merges, r) {
								t.Errorf("%s!%s: merge missing", sheet, ref)
							}
							expect(t, wb, sheet, map[string]string{grid.CellName(r.R1, r.C1): "Plan"})
						default:
							want.Location = "Rates!" + grid.CellName(r.Rows(), 1)
						}
						if !slices.Contains(sh.Links, want) {
							t.Errorf("%s: want %+v among %+v", sheet, want, sh.Links)
						}
					}
					if seen != len(sh.Links) {
						t.Errorf("%s: want %d links, got %+v", sheet, seen, sh.Links)
					}
				}
			})
		}
	})

	// A whole row must reach as far as a link, even where it covers
	// only empty cells. Check what a held workbook says before saving too.
	t.Run("held", func(t *testing.T) {
		src := patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
			return strings.Replace(s, `hyperlink ref="H1"`, `hyperlink ref="H1:K1"`, 1)
		})
		file := filepath.Join(t.TempDir(), "book.xlsx")
		st := NewState(src)
		st.Warm()
		held := Hold(file, st)
		defer held.End()
		held.Thinly(nil)
		held.AsBatch()
		held.WithFiles(true)
		e, err := OpenState(file, st)
		must(t, err)
		defer e.Close()
		_, err = e.CopyRange("Src", rng("1:1"), "Rates", rng("A3"), CopyOptions{})
		must(t, err)
		must(t, e.Save(false))
		now, _, err := held.State().laid()
		must(t, err)
		must(t, held.Settle())
		saved, err := ReadBytes(held.Data())
		must(t, err)
		for _, wb := range []*grid.Workbook{now, saved} {
			got := wb.Sheet("Rates").Links
			if len(got) != 3 || got[0].Span != rng("A3:C3") || got[1].Span != rng("D3:E3") || got[2].Span != rng("H3:K3") || got[2].URL != "plan.xlsx" {
				t.Errorf("copied links: %+v", got)
			}
		}
	})
}
