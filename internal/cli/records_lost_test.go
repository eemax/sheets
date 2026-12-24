package cli

import (
	"bytes"
	"encoding/json"
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A rule sheets cond made whose record a workbook can hold no more stays, and the
// command that did it says so, for sheets fmt takes off what no record names: in
// either editor, in words and in --json, and only the once.
func TestRecordsLostAreSaid(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	run := func(args ...string) string {
		t.Helper()
		var out bytes.Buffer
		if code := Main(args, strings.NewReader(""), &out, &out); code != 0 {
			t.Fatalf("%v: exit %d\n%s", args, code, out.String())
		}
		return out.String()
	}
	// ranges is a rule over pairs of rows, as many as a record holds.
	ranges := func() (sqref, refs string) {
		var a, b []string
		n := 0
		for row := 202; ; row += 4 {
			ref := fmt.Sprintf("Data!$B$%d:$B$%d", row, row+2)
			if n+len(ref)+len(b) > 8000 {
				break
			}
			n += len(ref)
			a, b = append(a, fmt.Sprintf("B%d:B%d", row, row+2)), append(b, ref)
		}
		return strings.Join(a, " "), strings.Join(b, ",")
	}
	long := "=OR($B9>90"
	for i := 0; len(long) < 235; i++ {
		long += fmt.Sprintf(",$B9=%d", 100+i)
	}
	long += ")"
	many, refs := ranges()
	kinds := map[string]struct{ rule, sqref, refs, why string }{
		"style":  {"", "", strings.ReplaceAll(refs, "$B$", "$Z$"), "its cells are too many ranges for a workbook to remember"},
		"ranges": {"=$B202>3", many, refs, "its cells are too many ranges for a workbook to remember"},
		"text":   {long, "A9:C12", "Data!$A$9:$C$12", "it is too long for a workbook to remember"},
	}
	for _, c := range []struct {
		kind string
		args []string // after the book
	}{
		{"ranges", []string{"rows", "insert", "Data!2", "--count", "900"}},
		{"ranges", []string{"cond", "Data!B203", "--clear"}},
		{"ranges", []string{"sheet", "rename", "Data", "A longer name"}},
		{"text", []string{"rows", "insert", "Data!2", "--count", "900"}},
		{"style", []string{"rows", "insert", "Data!2", "--count", "900"}},
		{"style", []string{"cols", "insert", "Data!D"}},
	} {
		for _, stream := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", stream)
			for _, asJSON := range []bool{false, true} {
				k := kinds[c.kind]
				f := excelize.NewFile()
				f.SetSheetName("Sheet1", "Data")
				for row := 1; row <= 1000; row++ {
					f.SetSheetRow("Data", fmt.Sprintf("A%d", row), &[]any{fmt.Sprint("r", row), row % 7, row % 5})
				}
				bold, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
				if err != nil {
					t.Fatal(err)
				}
				comment, says := `cond "`+k.rule+`" bold`, "but sheets fmt will take it off: "
				if c.kind == "style" {
					comment, says = "style fill=#12AB34", "but sheets fmt will not keep it: "
				} else if err := f.SetConditionalFormat("Data", k.sqref, []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: k.rule, Format: &bold}}); err != nil {
					t.Fatal(err)
				}
				if err := f.SetDefinedName(&excelize.DefinedName{Name: "_sheets.000001", RefersTo: k.refs, Comment: comment}); err != nil {
					t.Fatal(err)
				}
				book := filepath.Join(t.TempDir(), "book.xlsx")
				if err := f.SaveAs(book); err != nil {
					t.Fatal(err)
				}
				what := fmt.Sprintf("%s, %v, stream %s, json %v", c.kind, c.args, stream, asJSON)
				if text := run("cond", book, "Data", "--list"); strings.Contains(text, "not recorded") {
					t.Fatalf("%s: before: %.300s", what, text)
				}
				args := append([]string{c.args[0]}, c.args[1:]...)
				at := 1
				if c.args[0] != "cond" {
					at = 2
				}
				args = append(args[:at:at], append([]string{book}, args[at:]...)...)
				if asJSON {
					args = append(args, "--json")
				}
				out := run(args...)
				if n := strings.Count(out, says+k.why); n != 1 {
					t.Errorf("%s: said %d times\n%.1500s", what, n, out)
				}
				if asJSON && !json.Valid([]byte(out)) {
					t.Errorf("%s: %s", what, out)
				}
				g, err := excelize.OpenFile(book)
				if err != nil {
					t.Fatal(err)
				}
				for _, n := range g.GetDefinedName() {
					if strings.HasPrefix(n.Name, "_sheets.") {
						t.Errorf("%s: a record of %d letters over %d is left", what, len(n.Comment), len(n.RefersTo))
					}
				}
				if cfs, err := g.GetConditionalFormats(g.GetSheetName(0)); err != nil || c.kind != "style" && len(cfs) == 0 {
					t.Errorf("%s: the rule is gone: %v", what, err)
				}
				g.Close()
				f.Close()
			}
		}
	}
}
