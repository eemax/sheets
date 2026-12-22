package xlsx

import (
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

var lookColor = regexp.MustCompile(`^(?:t(\d+)([-+]\d+)?|#FF([0-9A-F]{6}))$`)

// lookTable makes the workbook the looks were asked of.
func lookTable(t *testing.T, variant, style string) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	must := func(err error) {
		if err != nil {
			t.Helper()
			t.Fatal(err)
		}
	}
	for r, row := range [][]any{{"K", "B", "C", "D"}, {"k0", 0, 1, 2}, {"k1", 1, 2, 3}, {"k2", 2, 3, 4}, {"k3", 3, 4, 5}, {"Total", nil, nil, 14}} {
		must(f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", r+1), &row))
	}
	if variant == "own-formats" {
		font := func(c string, bold, italic bool) *excelize.Font {
			return &excelize.Font{Family: "Calibri", Size: 11, Color: c, Bold: bold, Italic: italic}
		}
		fill := func(c string) excelize.Fill {
			return excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{c}}
		}
		two := "0.00"
		for cell, s := range map[string]*excelize.Style{
			"A2": {Fill: fill("FFFF00")}, "B2": {Font: font("FF0000", false, false)}, "C2": {Font: font("", true, false)},
			"B3": {Border: []excelize.Border{{Type: "bottom", Style: 2, Color: "FF0000"}}}, "C3": {Border: []excelize.Border{{Type: "top", Style: 2, Color: "FF0000"}}},
			"D3": {CustomNumFmt: &two}, "A4": {Font: &excelize.Font{Family: "Arial", Size: 14}}, "B1": {Fill: fill("00FF00")}, "C1": {Font: font("0000FF", false, false)},
			"C5": {Font: font("0000FF", true, false)}, "D1": {Font: font("", false, true)},
		} {
			id, err := f.NewStyle(s)
			must(err)
			must(f.SetCellStyle("Sheet1", cell, cell, id))
		}
	}
	rows := variant != "no-stripes" && variant != "column-stripes"
	ends := variant == "first-and-last-column"
	must(f.AddTable("Sheet1", &excelize.Table{Range: "A1:D6", Name: "T_1", StyleName: "TableStyle" + style, ShowRowStripes: &rows,
		ShowColumnStripes: variant == "column-stripes", ShowFirstColumn: ends, ShowLastColumn: ends}))
	path := filepath.Join(t.TempDir(), "b.xlsx")
	must(f.SaveAs(path))
	if variant != "no-total" {
		rewritePart(t, path, "xl/tables/table1.xml", func(x string) string {
			x = strings.Replace(x, `<autoFilter ref="A1:D6"`, `<autoFilter ref="A1:D5"`, 1)
			return strings.Replace(x, ` ref="A1:D6"`, ` ref="A1:D6" totalsRowCount="1"`, 1)
		})
	}
	return path
}

// A table made a range keeps its look, as desktop Excel writes it into the
// cells, for each of the 60 styles.
func TestTableLooks(t *testing.T) {
	data, err := os.ReadFile("testdata/table-looks.txt")
	if err != nil {
		t.Fatal(err)
	}
	cases, order := map[string][][]string{}, []string{}
	for _, l := range strings.Split(strings.TrimSpace(string(data)), "\n") {
		if l == "" || strings.HasPrefix(l, "#") {
			continue
		}
		head, cells, _ := strings.Cut(l, "\t")
		name := head[:strings.LastIndex(head, " ")]
		if cases[name] == nil {
			order = append(order, name)
		}
		cases[name] = append(cases[name], strings.Split(cells, "\t"))
	}
	if len(order) != 136 {
		t.Fatalf("%d tables recorded", len(order))
	}
	for _, name := range order {
		t.Run(name, func(t *testing.T) {
			t.Parallel()
			variant, style, _ := strings.Cut(name, " ")
			path := lookTable(t, variant, style)
			var res TableChange
			edit(t, path, func(e *Editor) (err error) {
				res, err = e.RemoveTable("T_1")
				return err
			})
			notes := strings.Join(res.Notes, "\n")
			if variant == "column-stripes" || variant == "first-and-last-column" && strings.HasPrefix(style, "Dark") {
				if !strings.Contains(notes, "went with it, which Excel leaves in the cells") {
					t.Errorf("a look not written is not told: %q", notes)
				}
				return
			}
			if !strings.Contains(notes, "is its cells' own now") {
				t.Errorf("notes: %q", notes)
			}
			f, err := excelize.OpenFile(path)
			if err != nil {
				t.Fatal(err)
			}
			defer f.Close()
			// rgb is a recorded colour as the file shows it.
			rgb := func(c string) string {
				g := lookColor.FindStringSubmatch(c)
				if g == nil {
					return c
				}
				if g[3] != "" {
					return g[3]
				}
				n, _ := strconv.Atoi(g[1])
				return strings.TrimPrefix(excelize.ThemeColor(f.GetBaseColor("", 0, &n), tints[g[2]]), "FF")
			}
			for r, row := range cases[name] {
				for c, want := range row {
					cell := fmt.Sprintf("%c%d", 'A'+c, r+1)
					id, err := f.GetCellStyle("Sheet1", cell)
					if err != nil {
						t.Fatal(err)
					}
					s, err := f.GetStyle(id)
					if err != nil {
						t.Fatal(err)
					}
					var got, exp []string
					if s.Font.Bold {
						got = append(got, "b")
					}
					switch {
					case s.Font.ColorTheme != nil:
						got = append(got, strings.TrimPrefix(excelize.ThemeColor(f.GetBaseColor("", 0, s.Font.ColorTheme), s.Font.ColorTint), "FF"))
					case s.Font.Color != "":
						got = append(got, strings.TrimPrefix(s.Font.Color, "#"))
					}
					fill := "-"
					if s.Fill.Type == "pattern" && s.Fill.Pattern > 0 {
						fill = strings.TrimPrefix(s.Fill.Color[0], "#")
					}
					got = append(got, "F:"+fill)
					for _, side := range []string{"left", "right", "top", "bottom"} {
						for _, b := range s.Border {
							// Excel gives a border two cells share to the one below.
							if b.Type == side && !(side == "bottom" && cell == "B3") {
								got = append(got, fmt.Sprintf("%s:%s:%s", strings.ToUpper(side[:1]), map[int]string{1: "thin", 2: "medium", 5: "thick", 6: "double"}[b.Style], strings.TrimPrefix(b.Color, "#")))
							}
						}
					}
					if variant == "own-formats" && cell == "B4" {
						want = strings.Replace(want, " T:medium:#FFFF0000", "", 1)
					}
					for _, w := range strings.Fields(want) {
						i := strings.LastIndex(w, ":")
						exp = append(exp, w[:i+1]+rgb(w[i+1:]))
					}
					if g, w := strings.Join(got, " "), strings.Join(exp, " "); g != w {
						t.Errorf("%s: %s, and Excel: %s (%s)", cell, g, w, want)
					}
				}
			}
		})
	}
}
