package cli

import (
	"bytes"
	"fmt"
	"path/filepath"
	"strings"
	"testing"
)

// Every method of the script API called with nothing given, or the wrong thing: it does its work or
// fails with an error the script can catch, and never takes sheets down.
func TestScriptNoArguments(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	book := filepath.Join(t.TempDir(), "b.xlsx")
	run := func(in string, args ...string) (out string, code int, broke any) {
		defer func() { broke = recover() }()
		var b bytes.Buffer
		code = Main(args, strings.NewReader(in), &b, &b)
		return b.String(), code, nil
	}
	for _, c := range [][]string{
		{"State,Units\nOpen,1\nShut,2\nOpen,3\n", "write", book, "Plain!A1"},
		{"State,Units\nOpen,1\nShut,2\nOpen,3\n", "write", book, "T!A1"},
		{"", "table", "add", book, "T!A1:B4", "--name", "Sales"},
		{"", "filter", book, "Plain", "State = Open"},
		{"", "filter", book, "Sales", "State = Open"},
		{"", "name", book, "Plain!B2:B4", "UnitCells"},
	} {
		if out, code, broke := run(c[0], c[1:]...); code != 0 || broke != nil {
			t.Fatalf("%v: %s %v", c[1:], out, broke)
		}
	}
	const sheet, table = "w.getWorksheet('Plain')", "w.getTable('Sales')"
	tried := 0
	for _, on := range []string{
		"w", sheet, table, "w.getNamedItem('UnitCells')", sheet + ".getRange('A1:B4')", sheet + ".getRange('A1:B4').getFormat()",
		sheet + ".getRange('A1:B4').getSort()", sheet + ".getRange('A1:B4').getVisibleView()", sheet + ".getAutoFilter()", sheet + ".getFreezePanes()",
		table + ".getAutoFilter()", table + ".getSort()", table + ".getColumn('Units')", table + ".getColumn('Units').getFilter()",
	} {
		out, code, broke := run("", "script", book, "--dry-run", "-e", fmt.Sprintf("function main(w: any) { const o: any = %s; const n = []; for (const k in o) if (typeof o[k] === 'function') n.push(k); console.log('has ' + n.join(' ')); }", on))
		names, ok := strings.CutPrefix(strings.SplitN(out, "\n", 2)[0], "has ")
		if code != 0 || broke != nil || !ok || names == "" {
			t.Errorf("%s: %s %v", on, out, broke)
			continue
		}
		for _, m := range strings.Fields(names) {
			tried++
			for _, given := range []string{"", "undefined", "null", "undefined, undefined, undefined", "'x'", "{}, {}", "-1, -1"} {
				code := fmt.Sprintf("function main(w: any) { try { %s.%s(%s) } catch (e) { console.log('caught') } }", on, m, given)
				if out, _, broke := run("", "script", book, "--dry-run", "-e", code); broke != nil || strings.Contains(out, "goroutine ") {
					t.Errorf("%s.%s(%s) takes sheets down: %v", on, m, given, broke)
				}
			}
		}
	}
	if tried < 100 {
		t.Errorf("%d methods tried: they are not listed", tried)
	}
}
