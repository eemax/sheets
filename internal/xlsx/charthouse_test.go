package xlsx

import (
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// charts/house_excel.xlsx holds a chart of each kind sheets draws, opened and
// saved by desktop Excel (16.118): Excel writes them its own way, and they
// are still charts in the house style, not ones somebody restyled.
func TestHouseChartsSavedByExcel(t *testing.T) {
	data, err := os.ReadFile("testdata/charts/house_excel.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	o, err := openCharts(data)
	if err != nil {
		t.Fatal(err)
	}
	if len(o.charts) != 24 {
		t.Fatalf("%d charts in the house style, want 24", len(o.charts))
	}
	for _, c := range o.charts {
		s, raw, ok := o.spec(c)
		if !ok {
			t.Errorf("%s: not read back", c.at())
			continue
		}
		part, _ := chartXML(s, c.id)
		if a, b := ChartLook([]byte(part)), ChartLook(raw); a != b {
			t.Errorf("%s: drawn as\n%s\nand Excel has\n%s", c.at(), a, b)
		}
		if a, b := labelled([]byte(part)), labelled(raw); a != b {
			t.Errorf("%s: labels at\n%s\nand Excel has\n%s", c.at(), a, b)
		}
		// Read from what is drawn, it is the same chart.
		again, ok := readHouse([]byte(part), c, o.names)
		if !ok {
			t.Errorf("%s: drawn anew, it is not read back", c.at())
			continue
		}
		wb, _ := o.book()
		again.dressAsDrawn(o.minor, o.accent)
		again.find(wb)
		again.ownWords(wb)
		if err := again.fill(wb); err != nil || !sameChart(s, again) {
			t.Errorf("%s: read back as %+v, was %+v (%v)", c.at(), again, s, err)
		}
	}
}

// A chart someone restyled in Excel is theirs: an edit leaves its look, and
// moves only the names, to where its lines end now.
func TestRestyledChartKeepsItsLook(t *testing.T) {
	path := fixture(t, "charts/house_excel.xlsx")
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	o, err := openCharts(data)
	if err != nil {
		t.Fatal(err)
	}
	i := slices.IndexFunc(o.charts, func(c houseChart) bool { return c.sheet == "trend" })
	part := o.charts[i].part
	raw, _ := o.p.raw(part)
	purple := strings.ReplaceAll(string(raw), "1F5FA8", "7A1FA2")
	if data, err = o.p.repack(data, map[string][]byte{strings.ToLower(part): []byte(purple)}); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, data, 0o644); err != nil {
		t.Fatal(err)
	}
	e, err := OpenEditor(path, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := e.DeleteRows("trend", 13, 13); err != nil {
		t.Fatal(err)
	}
	if err := e.Save(false); err != nil {
		t.Fatal(err)
	}
	now := sheetXML(t, path, part)
	if !strings.Contains(now, "7A1FA2") || strings.Contains(now, "1F5FA8") {
		t.Error("the colour given in Excel is gone")
	}
	if n := strings.Count(now, `<c:dLbl><c:idx val="10"/>`); n != 4 {
		t.Errorf("%d names stand at the lines' new end, want 4", n)
	}
}

func TestTitleNames(t *testing.T) {
	names := []string{"Norge", "Tyskland", "Butik", "E-handel", "Norge Syd"}
	for title, want := range map[string]string{
		"Norge gick om Tyskland i juni":  "Norge",
		"Tyskland passerades av Norge":   "Tyskland",
		"E-handeln gick om butik":        "E-handel",
		"Norge och Tyskland växer":       "",
		"Norge, Tyskland växer":          "",
		"Norge mot Tyskland":             "",
		"Norge Syd leder":                "Norge Syd",
		"Butikens andel krymper":         "Butik",
		"Omsättning per land":            "",
		"I juni slog E-handel butikerna": "E-handel",
	} {
		if got := TitleNames(title, names); got != want {
			t.Errorf("%q names %q, want %q", title, got, want)
		}
	}
}

// Whatever sheets draws it reads back as its own, and draws the same again:
// each type with each kind of data, and each thing that can stand out.
func TestEveryHouseChartIsReadBack(t *testing.T) {
	t.Parallel()
	path := filepath.Join(t.TempDir(), "book.xlsx")
	f := excelize.NewFile()
	rows := [][]any{{"Land", "Månad", "Intäkter", "Kostnader", "Budget", "Marginal", "Resultat", "Tillväxt"}}
	for i, l := range []string{"Sverige", "Norge", "Tyskland", "Finland", "Danmark", "Belgien"} {
		x := float64(i + 1)
		rows = append(rows, []any{l, 46023 + 31*i, 1.2e6 + 3e5*x, 1.1e6 + 1e5*x*x, 1.5e6 + 1e5*x, 0.31 - 0.02*x, (3 - x) * 1e5, (x - 3) / 50})
	}
	for r, row := range rows {
		if err := f.SetSheetRow("Sheet1", grid.CellName(r+1, 1), &row); err != nil {
			t.Fatal(err)
		}
	}
	for col, code := range map[string]string{"B": "yyyy-mm-dd", "C": `#,##0 "kr"`, "D": `#,##0 "kr"`, "E": `#,##0 "kr"`, "F": "0.0%", "G": `#,##0 "kr"`, "H": "0.0%"} {
		id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &code})
		if err != nil {
			t.Fatal(err)
		}
		if err := f.SetCellStyle("Sheet1", col+"2", col+"7", id); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	e, err := OpenEditor(path, false)
	if err != nil {
		t.Fatal(err)
	}
	n := 0
	var what []string
	for _, typ := range []string{"column", "bar", "line", "area", "pie", "scatter"} {
		for _, x := range []string{"A", "B", "C"} {
			for _, ys := range []string{"C", "G", "CD", "CDE", "CF", "GH", "CH", "DE"} {
				for mode := range 3 { // plain, stacked, against
					for focus := range 6 {
						spec := ChartSpec{Sheet: "Sheet1", Anchor: "J" + strconv.Itoa(1+20*n), Type: typ, Title: "En rubrik", Width: 640, Height: 360,
							Stacked: mode == 1, Categories: "Sheet1!$" + x + "$2:$" + x + "$7", CategoryName: "Sheet1!$" + x + "$1"}
						for _, y := range ys {
							spec.Series = append(spec.Series, SeriesSpec{Name: "Sheet1!$" + string(y) + "$1", Values: fmt.Sprintf("Sheet1!$%c$2:$%c$7", y, y)})
						}
						mixed := strings.ContainsAny(ys, "FH") && len(ys) == 2
						if (x == "C") != (typ == "scatter") || typ == "scatter" && strings.Contains(ys, "C") || mixed && (typ != "column" || mode > 0) || mode == 1 && len(ys) == 1 || typ == "pie" && (mode > 0 || len(ys) > 1) {
							continue
						}
						if mixed {
							spec.Rate = 2
						}
						if mode == 2 {
							if ys != "CD" && ys != "DE" || typ == "area" || typ == "scatter" {
								continue
							}
							spec.Against = 2
						}
						switch {
						case focus == 0:
						case focus <= 3 && len(ys) > 1 && focus <= len(ys) && mode != 2:
							spec.Focus, spec.FocusSeries = FocusSeries, focus-1
						case focus == 4 && (len(ys) == 1 || mode == 2) && typ != "scatter":
							spec.Focus, spec.FocusAt = FocusCategory, 2
						default:
							continue
						}
						if err := e.AddChart(spec); err != nil {
							continue // refused, and says why
						}
						n++
						what = append(what, fmt.Sprintf("%s %s by %s, mode %d, focus %d", typ, ys, x, mode, focus))
					}
				}
			}
		}
	}
	if n < 100 {
		t.Fatalf("%d charts drawn, want them all", n)
	}
	b, err := serialize(e.f.beside(), e.patches)
	if err != nil {
		t.Fatal(err)
	}
	o, err := openCharts(b)
	if err != nil {
		t.Fatal(err)
	}
	if len(o.charts) != n {
		t.Fatalf("%d charts in the house style, want %d", len(o.charts), n)
	}
	for _, c := range o.charts {
		s, raw, ok := o.spec(c)
		if !ok {
			t.Errorf("%s: not read back", what[c.id-1])
			continue
		}
		if part, _ := chartXML(s, c.id); part != string(raw) {
			i := 0
			for i < min(len(part), len(raw)) && part[i] == raw[i] {
				i++
			}
			t.Errorf("%s: drawn otherwise once read back:\n%.300s\nand was\n%.300s", what[c.id-1], part[max(i-60, 0):], raw[max(i-60, 0):])
		}
	}
}

// openpyxl writes an empty list of names. A chart's name goes into the
// workbook's one list: Excel does not open a file with two.
func TestChartNameWithAnEmptyList(t *testing.T) {
	data, err := os.ReadFile("testdata/chart_hand_sorted.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	p, _, err := openPkg(data)
	if err != nil {
		t.Fatal(err)
	}
	wbPart, _, _, _ := p.workbookParts()
	wb, _ := p.raw(wbPart)
	list := regexp.MustCompile(`<definedNames>.*</definedNames>`)
	if !list.Match(wb) {
		t.Fatal("the workbook has no names")
	}
	with := func(names string) []byte {
		b, err := p.repack(data, map[string][]byte{strings.ToLower(wbPart): list.ReplaceAll(wb, []byte(names))})
		if err != nil {
			t.Fatal(err)
		}
		return b
	}
	for _, empty := range []string{"", "<definedNames />", "<definedNames/>", "<definedNames></definedNames>"} {
		out, err := nameCharts(with(empty), map[string]string{focusName(1): "1", focusName(2): "1", focusName(3): "1"})
		if err != nil {
			t.Fatal(err)
		}
		q, _, _ := openPkg(out)
		b, _ := q.raw(wbPart)
		if n := len(namesOpened.FindAll(b, -1)); n != 1 || !strings.Contains(string(b), "_sheets.chart") {
			t.Errorf("%q: %d lists of names: %s", empty, n, b)
		}
		if r, err := Refusals(out); err != nil || len(r) > 0 {
			t.Errorf("%q: Excel would refuse it: %v %v", empty, r, err)
		}
	}
	two := with(`<definedNames /><definedNames><definedName name="a">1</definedName></definedNames>`)
	if r, _ := Refusals(two); len(r) != 1 || r[0].kind != "names" {
		t.Errorf("two lists of names: %v", r)
	}
}

// oneOfAKind is for the tests that try every sheet of every workbook: each edit
// looks after all charts of the file, so a book with a sheet for every kind of
// chart costs the square of them. The rule: of the sheets that hold a chart in
// the house style, the first by name of each kind is tried, a kind being what an
// edit has to follow: whether a series, a category or nothing stands out, in a pie,
// a scatter or another chart. Sheets without such a chart are all tried.
func oneOfAKind(t *testing.T, data []byte) func(sheet string) bool {
	t.Helper()
	o, err := openCharts(data)
	if err != nil {
		return func(string) bool { return true } // a file others open and refuse
	}
	left, seen := map[string]bool{}, map[string]bool{}
	for _, c := range o.charts {
		if _, had := left[c.sheet]; had {
			continue
		}
		s, _, _ := o.spec(c)
		kind := fmt.Sprint(s.Focus)
		if s.Type == "pie" || s.Type == "scatter" {
			kind += s.Type
		}
		left[c.sheet] = seen[kind]
		seen[kind] = true
	}
	return func(sheet string) bool { return !left[sheet] }
}

// The rule leaves few sheets of the book with every kind, and no kind out.
func TestOneOfAKind(t *testing.T) {
	data, err := os.ReadFile("testdata/charts/house_excel.xlsx")
	must(t, err)
	wb, err := ReadBytes(data)
	must(t, err)
	tried, got := oneOfAKind(t, data), []string{}
	for _, sh := range wb.Sheets {
		if tried(sh.Name) {
			got = append(got, sh.Name)
		}
	}
	if want := "compare whole area scatter barplan"; strings.Join(got, " ") != want {
		t.Errorf("sheets %q, want %q", strings.Join(got, " "), want)
	}
}
