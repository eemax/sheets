package main

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// fakeGraph answers as Microsoft Graph was seen to, so that these tests need
// no network, no Excel and no secret. It knows the few formulas they use.
type fakeGraph struct {
	mu      sync.Mutex
	files   map[string][]byte
	busy    int // how many requests to refuse first, with 429
	log     []string
	deleted int
}

func (f *fakeGraph) ServeHTTP(w http.ResponseWriter, r *http.Request) {
	f.mu.Lock()
	defer f.mu.Unlock()
	body, _ := io.ReadAll(r.Body)
	path := r.URL.Path
	reply := func(v any) { json.NewEncoder(w).Encode(v) }
	if path == "/login" {
		reply(map[string]any{"access_token": "t", "expires_in": 3600})
		return
	}
	f.log = append(f.log, r.Method+" "+path+" "+string(body[:min(len(body), 60)]))
	if f.busy > 0 {
		f.busy--
		w.Header().Set("Retry-After", "7")
		w.WriteHeader(429)
		return
	}
	id, rest, _ := strings.Cut(path[strings.LastIndex(path, "/drive/")+len("/drive/"):], "/workbook/")
	id = strings.TrimPrefix(id, "items/")
	switch {
	case r.Method == "PUT":
		id := fmt.Sprintf("f%d", len(f.files)+1)
		f.files[id] = body
		reply(map[string]string{"id": id})
		return
	case r.Method == "DELETE":
		delete(f.files, id)
		f.deleted++
		w.WriteHeader(204)
		return
	}
	book, err := excel.ReadBook(f.files[id])
	if err != nil {
		w.WriteHeader(404)
		return
	}
	switch {
	case rest == "createSession" && len(book.Sheets[0].Merges) > 1:
		w.WriteHeader(501)
		reply(map[string]any{"error": map[string]string{"code": "FileCorruptTryRepair", "message": "damaged"}})
	case rest == "createSession":
		w.WriteHeader(201)
		reply(map[string]string{"id": "x.N16.16.0.20813.42305,5.en-US"})
	case rest == "worksheets":
		reply(map[string]any{"value": []map[string]string{{"name": "S"}}})
	case strings.Contains(rest, "usedRange"):
		reply(map[string]string{"address": "S!A1:B3"})
	case strings.Contains(rest, "/range("):
		at := regexp.MustCompile(`'([A-Z]+\d+:[A-Z]+\d+)'`).FindStringSubmatch(rest)
		rg, _ := grid.ParseRange(at[1])
		var vals, forms [][]any
		var types [][]string
		for row := rg.R1; row <= rg.R2; row++ {
			var v, g []any
			var ty []string
			for col := rg.C1; col <= rg.C2; col++ {
				val, form, kind := any(""), any(""), "Empty"
				if c := book.Sheets[0].Cells[[2]int{row, col}]; c != nil {
					switch {
					case strings.HasPrefix(c.Stored, "TEXTJOIN"): // no _xlfn.
						val, form, kind = "#NAME?", "="+c.Formula, "Error"
					case c.Formula != "":
						val, form, kind = float64(row*2), "="+c.Formula, "Double"
					case c.V.Kind == excel.Number:
						val, form, kind = c.V.Num, c.V.Num, "Double"
					default:
						val, form, kind = c.V.Str, c.V.Str, "String"
					}
				}
				v, g, ty = append(v, val), append(g, form), append(ty, kind)
			}
			vals, forms, types = append(vals, v), append(forms, g), append(types, ty)
		}
		reply(map[string]any{"values": vals, "formulas": forms, "valueTypes": types})
	default: // calculate, closeSession
		w.WriteHeader(204)
	}
}

// serve puts a fake Graph in the real one's place, and gives what it waits.
func serve(t *testing.T, f *fakeGraph) *[]time.Duration {
	f.files = map[string][]byte{}
	s := httptest.NewServer(f)
	var waits []time.Duration
	old := newGraph
	newGraph = func() (*excel.Graph, error) {
		return &excel.Graph{Base: s.URL, Login: s.URL + "/login", Folder: "x", Timeout: 5 * time.Second, Tries: 4,
			Wait: func(d time.Duration) { waits = append(waits, d) }}, nil
	}
	t.Cleanup(func() { newGraph = old; s.Close() })
	return &waits
}

// TestPlant catches the three planted faults, as `oracle plant` does live.
func TestPlant(t *testing.T) {
	f := &fakeGraph{busy: 2}
	waits := serve(t, f)
	if err := plant(nil); err != nil {
		t.Fatal(err)
	}
	if len(*waits) != 2 || (*waits)[0] != 7*time.Second {
		t.Errorf("waited %v, want 7s twice, as Retry-After said", *waits)
	}
	if len(f.files) != 0 || f.deleted != 4 {
		t.Errorf("%d uploads left, %d deleted of 4", len(f.files), f.deleted)
	}
	n := 0
	for _, l := range f.log {
		if strings.Contains(l, "createSession") {
			n++
			if !strings.Contains(l, `{"persistChanges":false}`) {
				t.Errorf("a session that could save: %s", l)
			}
		}
	}
	if n != 4 {
		t.Errorf("%d sessions for 4 files", n)
	}
}

// TestCompareSpill holds sheets to every cell of a spill, and tells a
// difference a formula makes from one it takes over.
func TestCompareSpill(t *testing.T) {
	w := excel.NewWriter()
	w.Sheet("S")
	w.Cell(1, 1, excel.Num(1), "")
	w.Formula(1, 2, "A1:A3*2", excel.Dynamic)
	w.Formula(1, 4, "SUM(B1:B3)", excel.Plain)
	w.Cell(2, 1, excel.Num(2), "")
	w.Cell(3, 1, excel.Num(3), "")
	data, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	ask := func(b3, d1 float64) map[string]string {
		blank := excel.Value{}
		c, err := compare(data, webAnswers{&excel.Reply{Sheets: []excel.ReplySheet{{Name: "S", R1: 1, C1: 1, Values: [][]excel.Value{
			{excel.Num(1), excel.Num(2), blank, excel.Num(d1)}, {excel.Num(2), excel.Num(4)}, {excel.Num(3), excel.Num(b3)}}}}}})
		if err != nil {
			t.Fatal(err)
		}
		got := map[string]string{}
		for _, o := range c.All {
			got[o.Cell] = strings.TrimSpace(o.Kind + " " + o.Own)
		}
		return got
	}
	for _, x := range []struct {
		b3, d1       float64
		wantB, wantD string
	}{
		{6, 12, "agree", "agree"},
		{6 + 6e-13, 12, "agree", "agree"}, // the 13th digit after the point is past the 15 Excel shows
		{7, 13, "differ own", "differ follows"},
		{6, 13, "agree", "differ own"},
	} {
		if got := ask(x.b3, x.d1); got["B1"] != x.wantB && !(x.wantB == "agree" && got["B1"] == "close") || got["D1"] != x.wantD {
			t.Errorf("B3 %v, D1 %v: %v, want B1 %s, D1 %s", x.b3, x.d1, got, x.wantB, x.wantD)
		}
	}
}

// TestRecordedAnswersAreExcels makes the fixtures again from the raw
// answers both Excels gave, and wants the same bytes: no one edited them, and
// what a new recording runs still works.
func TestRecordedAnswersAreExcels(t *testing.T) {
	t.Chdir("../..")
	cases, err := excel.ReadCases(casesDir)
	if err != nil {
		t.Fatal(err)
	}
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		t.Fatal(err)
	}
	cases, own := excel.Batches(cases)
	for i, name := range ownNames(own) {
		book, err := excel.CaseBook(data, own[i])
		if err != nil {
			t.Fatal(err)
		}
		if err := sameAsked(filepath.Join(keptDir, name), book); err != nil {
			t.Fatalf("%s: %v", name, err)
		}
	}
	book, err := excel.CaseBook(data, cases)
	if err != nil {
		t.Fatal(err)
	}
	if err := sameAsked(keptDir, book); err != nil {
		t.Fatal(err)
	}
	desk, src, web, err := readRaw(keptDir)
	if err != nil {
		t.Fatal(err)
	}
	out := t.TempDir()
	if err := writeAnswers(out, cases, desk, src, web); err != nil {
		t.Fatal(err)
	}
	if err := writeOwn(out, keptDir, own); err != nil {
		t.Fatal(err)
	}
	files, _ := filepath.Glob(filepath.Join(out, "*.txt"))
	if len(files) < 19 {
		t.Errorf("%d files, want 19", len(files))
	}
	for _, f := range files {
		a, _ := os.ReadFile(f)
		b, _ := os.ReadFile(filepath.Join(answersDir, filepath.Base(f)))
		if !bytes.Equal(a, b) {
			t.Errorf("%s is not what Excel answered: record again (docs/excel-oracle.md)", filepath.Base(f))
		}
	}
	for _, want := range []string{src.Version, src.Language, src.Date, web.Source.Version, web.Source.Language} {
		if want == "" {
			t.Errorf("a source without its version, language or date: %+v, %+v", src, web.Source)
		}
	}
}

// TestReadsWhatExcelSaved holds sheets' reader to every value of two workbooks
// desktop Excel saved. What it reads otherwise today is listed here by its
// finding (docs/excel-findings.md); a fix removes the lines.
func TestReadsWhatExcelSaved(t *testing.T) {
	known := map[string]string{ // what Excel shows, and what sheets reads
	}
	cells, seen := 0, map[string]int{}
	for _, file := range []string{"recorded/desktop.xlsx", "saved-spill.xlsx"} {
		file = filepath.Join("testdata", file)
		b, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		want, err := excel.ReadBook(b)
		if err != nil {
			t.Fatal(err)
		}
		got, err := xlsx.Read(file)
		if err != nil {
			t.Fatal(err)
		}
		for _, s := range got.Sheets {
			for _, c := range want.Sheet(s.Name).Sorted() {
				cells++
				v := fromGrid(s.Get(c.Row, c.Col))
				if excel.Compare(v, c.V) != excel.Differs {
					continue
				}
				if says, ok := known[c.V.String()]; ok && says == v.String() {
					seen[c.V.String()]++
					continue
				}
				t.Errorf("%s!%s: sheets reads %s, Excel shows %s", s.Name, grid.CellName(c.Row, c.Col), v, c.V)
			}
		}
	}
	for shows := range known {
		if seen[shows] == 0 {
			t.Errorf("sheets reads Excel's %s now: take it out of known", shows)
		}
	}
	t.Logf("%d cells, read otherwise: %v", cells, seen)
}
