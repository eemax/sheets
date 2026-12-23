package xlsx

import (
	"os"
	"slices"
	"strings"
	"testing"
)

// chart_house_excel.xlsx holds a chart of each kind sheets draws, opened and
// saved by desktop Excel (16.118): Excel writes them its own way, and they
// are still charts in the house style, not ones somebody restyled.
func TestHouseChartsSavedByExcel(t *testing.T) {
	data, err := os.ReadFile("testdata/chart_house_excel.xlsx")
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
		if a, b := chartLook([]byte(part)), chartLook(raw); a != b {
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
	path := fixture(t, "chart_house_excel.xlsx")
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
