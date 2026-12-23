package sheets_test

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"io"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets"
)

const landSales = "sheet add Sales\nwrite Sales!A1 <<END\nLand\tSales\nSweden\t410\nNorway\t980\nDenmark\t530\nFinland\t305\nIceland\t120\nEND"

// chartFiles are the charts of a workbook as its file has them, and the hidden
// names they read.
func chartFiles(t *testing.T, w *sheets.Workbook) string {
	t.Helper()
	data, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out []string
	for _, f := range zr.File {
		if !strings.HasPrefix(f.Name, "xl/charts/chart") && f.Name != "xl/workbook.xml" {
			continue
		}
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		if err != nil {
			t.Fatal(err)
		}
		if f.Name == "xl/workbook.xml" {
			_, names, _ := strings.Cut(string(b), "<definedNames>")
			names, _, _ = strings.Cut(names, "</definedNames>")
			b = []byte(names)
		}
		out = append(out, f.Name+"\n"+string(b))
	}
	slices.Sort(out)
	return strings.Join(out, "\n")
}

// loudest is the category of the one chart of a sheet whose point has a colour
// of its own, "" for none.
func loudest(t *testing.T, w *sheets.Workbook, sheet string) string {
	t.Helper()
	v, err := w.View(sheet)
	if err != nil || len(v.Charts) != 1 {
		t.Fatalf("the charts are %+v %v", v.Charts, err)
	}
	for _, s := range v.Charts[0].Series {
		var first int
		if _, err := fmt.Sscanf(s.Categories, sheet+"!$A$%d:", &first); err != nil {
			t.Fatalf("%s: %v", s.Categories, err)
		}
		for i, c := range s.PointColors {
			if c != "" && c != s.Color {
				return w.Cell(sheets.Place{Sheet: sheet, Row: first + i, Col: 1}).String()
			}
		}
	}
	return ""
}

// A chart in the house style is an edit like any other in a workbook held: what
// was done to it is said, it can be taken out and put back, and it stays true to
// the cells whatever comes and goes under it.
func TestHeldChart(t *testing.T) {
	const (
		note = iota
		add
		sorted
		row
		typed
		about
	)
	lines := []string{
		"set Sales!D1 Draft",
		"chart add Sales!A1:B6 --at Sales!E1 --type bar --title 'Norway leads'",
		"sort Sales!A1:B6 Sales:desc",
		"rows insert Sales!4",
		"set Sales!A4 Estonia Sales!B4 1500",
		"chart set Sales!E1 --title 'Denmark is next' --focus Denmark",
	}
	h := ledHistory(t, landSales, lines...)
	made := h.Changes()

	for i, want := range map[int][]string{
		add:   {`added bar chart "Norway leads" at Sales!E1`, "Norway stands out"},
		about: {"Sales!E1: bar", "Denmark is next"},
	} {
		for _, w := range want {
			if !strings.Contains(made[i].Said[0].Text, w) {
				t.Errorf("%s says %q, without %q", lines[i], made[i].Said[0].Text, w)
			}
		}
		if !made[i].Changed() {
			t.Errorf("%s changed nothing", lines[i])
		}
	}
	for i, want := range map[int]string{add: "Norway", sorted: "Norway", row: "Norway", typed: "Norway", about: "Denmark"} {
		if got := loudest(t, made[i].After, "Sales"); got != want {
			t.Errorf("after %s %q stands out, not %s", lines[i], got, want)
		}
	}
	for i, l := range lines[:about] {
		if strings.Contains(made[i].Report(), "Norway leads") != (i == typed) {
			t.Errorf("%s reports %q", l, made[i].Report())
		}
	}

	// Taken out and put back, against the commands that are left, run one after the
	// other on the workbook as it was.
	afresh := func(g *sheets.History) *sheets.Workbook {
		w := ledHistory(t, landSales).Now()
		for _, c := range g.Changes() {
			if c == nil {
				continue
			}
			made, err := w.Run(c.Commands...)
			if err != nil {
				t.Fatal(err)
			}
			w = made.After
		}
		return w
	}
	whole := chartFiles(t, h.Now())
	for _, c := range []struct {
		out  []int
		loud string
	}{{[]int{note}, "Denmark"}, {[]int{sorted}, "Denmark"}, {[]int{about}, "Norway"}, {[]int{sorted, about}, "Norway"}, {[]int{typed}, "Denmark"}, {[]int{add, about}, ""}} {
		g, err := h.Without(c.out...)
		if err != nil {
			t.Errorf("without %v: %v", c.out, err)
			continue
		}
		if got, want := chartFiles(t, g.Now()), chartFiles(t, afresh(g)); got != want {
			t.Errorf("without %v the chart is\n%s\nnot\n%s", c.out, got, want)
		}
		if c.loud == "" {
			if v, err := g.Now().View("Sales"); err != nil || len(v.Charts) > 0 {
				t.Errorf("without %v there is still a chart: %+v %v", c.out, v.Charts, err)
			}
		} else if got := loudest(t, g.Now(), "Sales"); got != c.loud {
			t.Errorf("without %v %q stands out, not %s", c.out, got, c.loud)
		}
		back, err := g.With(c.out...)
		if err != nil {
			t.Errorf("%v put back: %v", c.out, err)
		} else if chartFiles(t, back.Now()) != whole {
			t.Errorf("%v put back, the chart is another one", c.out)
		}
	}
	// What is done to a chart does not stand without it.
	var stands *sheets.Stands
	if _, err := h.Without(add); !errors.As(err, &stands) {
		t.Errorf("a chart taken out from under its edit: %v", err)
	}
}

// A figure typed in a held workbook is at hand before its file is written. Under a
// chart it has to reach the chart too.
func TestHeldChartTyped(t *testing.T) {
	h := ledHistory(t, landSales, "chart add Sales!A1:B6 --at Sales!D2 --type column --title 'Norway leads'")
	w := h.Now()
	w.Ready()
	for _, line := range []string{"set Sales!B3 990", "set Sales!A3 Norge", "set Sales!G30 7", "set Sales!B2 5000"} {
		c, err := w.Run(sheets.Cmd(strings.Fields(line)...))
		if err != nil {
			t.Fatal(err)
		}
		data, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		cold, err := sheets.Open("t.xlsx", data) // nothing is known of it yet
		if err != nil {
			t.Fatal(err)
		}
		slow, err := cold.Run(c.Commands...)
		if err != nil {
			t.Fatal(err)
		}
		if got, want := chartFiles(t, c.After), chartFiles(t, slow.After); got != want {
			t.Errorf("%s: the chart is\n%s\nnot\n%s", line, got, want)
		}
		if got, want := c.Report(), slow.Report(); got != want {
			t.Errorf("%s reports %q, not %q", line, got, want)
		}
		if line == "set Sales!B2 5000" && !strings.Contains(c.Report(), "Sales!D2") {
			t.Errorf("%s says nothing of the chart: %q", line, c.Report())
		}
		w = c.After
	}
}

// What a chart is told to draw is said by headers, letters or cells: each is led to
// where it stands once a change before it is taken out, or refused.
func TestHeldChartWords(t *testing.T) {
	const base = "sheet add S\nsheet add Board\nwrite S!A1 <<END\nLand\tSales\tPlan\tCost\nSweden\t410\t400\t99\nNorway\t980\t900\t45\nDenmark\t530\t600\t51\nEND\nchart add S!A1:C4 --y Sales --type bar --at Board!B2"
	for _, c := range []struct{ first, last, want, wrong string }{
		{"cols insert S!A", "chart set Board!B2 --y E", "chart set --y D Board!B2", ""},
		{"cols insert S!A", "chart set Board!B2 --y Cost", "chart set --y Cost Board!B2", ""},
		{"cols insert S!A", "chart set Board!B2 --y Cost,D", "chart set --y Cost,C Board!B2", ""},
		{"cols insert S!A", "chart set Board!B2 --add D", "chart set --add C Board!B2", ""},
		{"cols insert S!A", "chart set Board!B2 --against Plan", "chart set --against Plan Board!B2", ""},
		{"rows insert S!1 -n 2", "chart set Board!B2 --y D4:D6", "chart set --y D2:D4 Board!B2", ""}, // of S, which it reads
		{"rows insert Board!1 -n 2", "chart set Board!B4 --y D2:D4", "chart set --y D2:D4 Board!B2", ""},
		{"rows insert S!1 -n 2", "chart set Board!B2 --focus Norway --subtitle kr", "chart set --focus Norway --subtitle kr Board!B2", ""},
		{"rows insert S!1 -n 2", "chart set Board!B2 --through 5", "", "cannot be told"},
		{"set S!B1 Cost S!D1 Sales", "chart set Board!B2 --y Cost", "", "another one"},
		{"cols insert S!A", "chart add S!B1:E4 --y C --against D --at S!H9", "chart add --y B --against C --at S!G9 S!A1:D4", ""},
	} {
		g, err := ledHistory(t, base, c.first, c.last).Without(0)
		if c.wrong != "" {
			if err == nil || !strings.Contains(err.Error(), c.wrong) {
				t.Errorf("%s, without %s: %v", c.last, c.first, err)
			}
			continue
		}
		if err != nil {
			t.Errorf("%s, without %s: %v", c.last, c.first, err)
			continue
		}
		if got := strings.ReplaceAll(g.Changes()[1].Commands[0].String(), "'", ""); got != c.want {
			t.Errorf("%s, without %s: %s, not %s", c.last, c.first, got, c.want)
		}
	}
}
