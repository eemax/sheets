package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

var (
	filterSays = regexp.MustCompile(`^on (\S+): (?:table (\S+) )?autoFilter (ref="[^"]*") \((.*)\)$`)
	hiddenSays = regexp.MustCompile(`^on (\S+): rows (\d+):(\d+) (?:level \d+ )?hidden$`)
)

// inXML turns an element as the recorded answers say it back into XML:
// filters (filter val="Open", filter val="x").
func inXML(s string) string {
	var out strings.Builder
	var open []string
	quoted, name := false, ""
	start := func() {
		if name != "" {
			out.WriteString(">")
			open = append(open, name)
			name = ""
		}
	}
	end := func() {
		if name != "" {
			out.WriteString("/>")
			name = ""
		}
	}
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case c == '"':
			quoted = !quoted
			out.WriteByte(c)
		case quoted && c == '\\' && i+1 < len(s):
			i++
			out.WriteString(map[byte]string{'n': "&#10;", 't': "&#9;", '"': "&quot;", '\\': "\\"}[s[i]])
		case quoted:
			out.WriteString(strings.NewReplacer("<", "&lt;", "&", "&amp;").Replace(string([]byte{c})))
		case c == '(':
			start()
		case c == ')':
			end()
			out.WriteString("</" + open[len(open)-1] + ">")
			open = open[:len(open)-1]
		case c == ',':
			end()
		case name == "" && c != ' ':
			j := i
			for j < len(s) && !strings.ContainsRune(" ,()", rune(s[j])) {
				j++
			}
			name = s[i:j]
			out.WriteString("<" + name)
			i = j - 1
		case name != "":
			out.WriteByte(c)
		}
	}
	end()
	return out.String()
}

// TestFilterAsExcel holds the judging of filters to Excel: over the cells of
// each recorded scenario's workbook, the filter Excel stored shows the rows Excel
// showed.
func TestFilterAsExcel(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	names := strings.Fields("text text-order numbers numbers-two calc values values-one dates dates-in top average second shown orders table odd-text odd-days")
	edits, err := excel.ReadEdits(filepath.Join(excelEdits, "cases"), "../..")
	if err != nil {
		t.Fatal(err)
	}
	judged, unsaid := 0, []string{}
	for _, e := range edits {
		if !slices.Contains(names, strings.TrimPrefix(e.Name, "filter-")) {
			continue
		}
		b, err := os.ReadFile(filepath.Join(excelEdits, e.Name+".txt"))
		if err != nil {
			t.Fatal(err)
		}
		want, err := excel.ParseEditAnswer(e.Name, b)
		if err != nil {
			t.Fatal(err)
		}
		file := filepath.Join(t.TempDir(), "book.xlsx")
		if err := os.WriteFile(file, e.Before, 0o644); err != nil {
			t.Fatal(err)
		}
		wb, err := book.Open(file)
		if err != nil {
			t.Fatal(err)
		}
		hidden := map[string]map[int]bool{}
		for _, l := range want.After {
			if g := hiddenSays.FindStringSubmatch(l); g != nil {
				var from, to int
				fmt.Sscan(g[2], &from)
				fmt.Sscan(g[3], &to)
				for r := from; r <= to; r++ {
					if hidden[g[1]] == nil {
						hidden[g[1]] = map[int]bool{}
					}
					hidden[g[1]][r] = true
				}
			}
		}
		for _, l := range want.After {
			g := filterSays.FindStringSubmatch(l)
			if g == nil || !strings.Contains(g[4], "filterColumn") || g[1] == "T06" && g[2] == "" { // T06: the table's filter over the same rows was set later
				continue
			}
			text := "<autoFilter " + g[3] + ">" + inXML(g[4]) + "</autoFilter>"
			f, err := filter.Parse(text)
			if err != nil {
				t.Errorf("%s: %s: %v in %s", e.Name, g[1], err, text)
				continue
			}
			s := wb.Sheet(g[1])
			on := filter.Over(wb, s, g[2], f)
			show, err := on.Judge(nil)
			if err != nil {
				t.Logf("%s: %s: not judged: %v", e.Name, g[1], err)
				continue
			}
			judged++
			// The same asked of a held workbook: with the choices as they are, and in words.
			q := xlsx.Asking{WB: wb, Recent: &xlsx.Recent{}}
			target := grid.FormatRef(g[1], f.Ref)
			conds := Conditions(q, g[1], on)
			for _, inWords := range []bool{false, true} {
				if inWords {
					if slices.ContainsFunc(conds, func(c Condition) bool { return c.Words == "" }) {
						unsaid = append(unsaid, e.Name+": "+on.Words())
						break
					}
					for i := range conds {
						conds[i].Own = nil
					}
				} else {
					for i := range conds {
						conds[i].Words, conds[i].Says = "", conds[i].Words
					}
				}
				_, a, err := AskFilter(q, target, conds)
				if !inWords {
					for i := range conds {
						conds[i].Words = conds[i].Says
					}
				}
				if err != nil {
					t.Errorf("%s: %s by %+v: %v", e.Name, target, conds, err)
					continue
				}
				for i, yes := range show {
					if _, in := slices.BinarySearch(a.Rows, on.Rows().R1+i); in != yes {
						t.Errorf("%s: %s by %+v: asked, row %d shows: %v", e.Name, target, conds, on.Rows().R1+i, in)
					}
				}
			}
			for i, yes := range show {
				if row := on.Rows().R1 + i; yes == hidden[g[1]][row] {
					cell := func(id int) string {
						c, _ := filter.CellOf(wb, wb.Value(s, row, f.Ref.C1+id))
						return fmt.Sprintf("%q", c.Shown)
					}
					var held []string
					for _, c := range f.Columns {
						held = append(held, cell(c.ID))
					}
					t.Errorf("%s: %s by %s: row %d (%s) shows: sheets %v, Excel %v", e.Name, grid.QuoteSheet(g[1]), on.Words(), row, strings.Join(held, ", "), yes, !yes)
				}
			}
		}
	}
	t.Logf("%d judged; %d without words: %q", judged, len(unsaid), unsaid)
	if len(unsaid)*6 > judged {
		t.Error("too many filters have no words: only those of a value that no cell shows should")
	}
	if judged < 200 {
		t.Errorf("%d filters judged: the answers are not read", judged)
	}
}

// A row below the filter may extend beyond its header. A missing label
// ends the suggestion just like an empty cell in the middle of the row.
func TestFilterBeyondShortHeader(t *testing.T) {
	s := grid.NewSheet("Data")
	s.Set(1, 1, grid.Cell{Kind: grid.Text, Text: "Item"})
	s.Set(2, 2, grid.Cell{Kind: grid.Number, Num: 3})
	s.Filter = grid.Range{R1: 1, R2: 2, C1: 1, C2: 1}
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s}}
	if _, _, err := filterWords(wb, s, s.Filter, "B top 3"); err == nil || strings.Contains(err.Error(), "columns beside") {
		t.Fatalf("missing header: %v", err)
	}
	s.Set(1, 2, grid.Cell{Kind: grid.Text, Text: "Units"})
	if _, _, err := filterWords(wb, s, s.Filter, "Units top 3"); err == nil || !strings.Contains(err.Error(), "columns beside") {
		t.Fatalf("adjacent header: %v", err)
	}
}
