package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The edits of tables and names on every workbook of the fuzz pool and the
// fixtures (openpyxl's and XlsxWriter's), by either editor: what an edit has
// nothing to do with is as it was. Tables, names, validations, conditional
// formats and charts of other sheets are the same, and the other tables'
// parts too, but for what follows a reference; a refusal leaves the editor
// able to save the file as it was.
func TestEditsKeepTheRest(t *testing.T) {
	var files []string
	for _, dir := range []string{filepath.Join("..", "fuzz", "testdata", "pool"), "testdata"} {
		fs, _ := filepath.Glob(filepath.Join(dir, "*.xlsx"))
		files = append(files, fs...)
	}
	done, refused := map[string]int{}, map[string]int{}
	for i, path := range files {
		data, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		wb, err := ReadBytes(data)
		if err != nil {
			continue
		}
		for _, s := range wb.Sheets {
			for _, tb := range s.Tables {
				if len(tb.Columns) == 0 {
					continue
				}
				last := tb.Columns[len(tb.Columns)-1]
				type op struct {
					kind string
					run  func(e *Editor) error
				}
				ops := []op{
					{"add at the end", func(e *Editor) error { _, err := e.AddTableColumn(tb.Name, "New one", "", "ROW()*2"); return err }},
					{"add at the front", func(e *Editor) error { _, err := e.AddTableColumn(tb.Name, "New one", tb.Columns[0], ""); return err }},
					{"add before the last", func(e *Editor) error { _, err := e.AddTableColumn(tb.Name, "New one", last, "ROW()*2"); return err }},
					{"delete the first", func(e *Editor) error { _, err := e.DeleteTableColumn(tb.Name, tb.Columns[0]); return err }},
					{"delete the last", func(e *Editor) error { _, err := e.DeleteTableColumn(tb.Name, last); return err }},
					{"type below", func(e *Editor) error {
						return e.Set(s.Name, tb.Range.R2+1, tb.Range.C1, input.Value{Kind: grid.Text, Text: "typed"})
					}},
					{"type beside", func(e *Editor) error {
						return e.Set(s.Name, tb.Range.R1, tb.Range.C2+1, input.Value{Kind: grid.Text, Text: "typed"})
					}},
				}
				if i%2 == 1 {
					ops[0], ops[2] = ops[2], ops[0]
				}
				for _, o := range ops {
					name := fmt.Sprintf("%s: %s of %s", filepath.Base(path), o.kind, tb.Name)
					e, err := OpenEditorData("x.xlsx", data)
					if err != nil {
						t.Fatal(err)
					}
					if err := o.run(e); err != nil {
						refused[o.kind]++
						if strings.Contains(err.Error(), "internal error") {
							t.Errorf("%s: %v", name, err)
						}
						if n := len(e.Effects()[0].Ops); n != 0 || len(e.changed) != 0 {
							t.Errorf("%s: refused (%v), with changes made", name, err)
						}
						e.Close()
						continue
					}
					out, err := e.Render()
					e.Close()
					if err != nil {
						t.Errorf("%s: %v", name, err)
						continue
					}
					done[o.kind]++
					checkTables(t, name, out)
					grew := map[string]int{"add at the end": 1, "add at the front": 1, "add before the last": 1, "delete the first": -1, "delete the last": -1}
					if n := grew[o.kind]; n != 0 {
						now, err := ReadBytes(out)
						if err != nil {
							t.Fatal(err)
						}
						want := tb.Range
						want.C2 += n
						for _, x := range now.Sheet(s.Name).Tables {
							if x.Name == tb.Name && (x.Range != want || n > 0 && strings.Contains(strings.Join(x.Columns, "|"), "Column1") != strings.Contains(strings.Join(tb.Columns, "|"), "Column1")) {
								t.Errorf("%s: it is %s (%q), want %s", name, x.Range, x.Columns, want)
							}
						}
					}
					keptElsewhere(t, name, data, out, s.Name, tb.Name)
				}
			}
		}
	}
	t.Logf("done: %v, refused: %v", done, refused)
	for _, k := range []string{"add at the end", "add at the front", "add before the last", "delete the first", "delete the last", "type below", "type beside"} {
		if done[k] < 10 {
			t.Errorf("%s: done %d times", k, done[k])
		}
	}
}

// checkTables holds every table of a file to what Excel needs of its part.
func checkTables(t *testing.T, name string, data []byte) {
	t.Helper()
	wb, layouts, _, err := parse(data)
	if err != nil {
		t.Errorf("%s: %v", name, err)
		return
	}
	for _, s := range wb.Sheets {
		for _, tb := range layouts[s.Name].tables {
			els := tableColumnElem.FindAll(tb.xml, -1)
			if len(els) != tb.ref.Cols() || !bytes.Contains(tb.xml, []byte(fmt.Sprintf(`<tableColumns count="%d"`, len(els)))) {
				t.Errorf("%s: table %s over %s has %d columns: %s", name, tb.name, tb.ref, len(els), tb.xml)
			}
			ids, names := map[string]bool{}, map[string]bool{}
			for i, el := range els {
				id := string(tableColID.FindSubmatch(el)[1])
				col := strings.ToLower(columnNames(tb.xml)[i])
				if ids[id] || names[col] {
					t.Errorf("%s: table %s: column %d repeats id %s or name %q", name, tb.name, i, id, col)
				}
				ids[id], names[col] = true, true
				if head := s.Get(tb.ref.R1, tb.ref.C1+i); tb.headers > 0 && !strings.EqualFold(head.Text, decodeColumnName(columnNames(tb.xml)[i])) {
					t.Errorf("%s: table %s: column %q under header %q", name, tb.name, columnNames(tb.xml)[i], head.Text)
				}
			}
			if m := filterRef.FindSubmatch(tb.xml); m != nil {
				r, err := grid.ParseRange(string(m[1]))
				want := tb.ref
				want.R2 -= tb.totals
				if err != nil || r != want {
					t.Errorf("%s: table %s over %s filters %s", name, tb.name, tb.ref, m[1])
				}
			}
		}
	}
}

// keptElsewhere holds all that is not on a sheet, nor reads it, to what it
// was.
func keptElsewhere(t *testing.T, name string, before, after []byte, sheet, table string) {
	t.Helper()
	a, err := Features(before)
	if err != nil {
		t.Fatal(err)
	}
	b, err := Features(after)
	if err != nil {
		t.Errorf("%s: %v", name, err)
		return
	}
	say := func(f Feature) string {
		return fmt.Sprintf("%s|%s|%s|%s|%s|%v", f.Kind, f.Sheet, f.Where, f.What, f.Rule, f.Series)
	}
	reads := func(f Feature) bool {
		text := strings.ToLower(say(f))
		return strings.EqualFold(f.Sheet, sheet) || strings.Contains(text, strings.ToLower(sheet)) || strings.Contains(text, strings.ToLower(strings.ReplaceAll(sheet, "'", "''"))) || strings.Contains(text, strings.ToLower(table)+"[")
	}
	have := map[string]int{}
	for _, f := range b {
		have[say(f)]++
	}
	count := map[string][2]int{}
	for _, f := range a {
		n := count[f.Kind]
		n[0]++
		count[f.Kind] = n
		if !reads(f) {
			if have[say(f)] == 0 {
				t.Errorf("%s: gone or changed: %s", name, say(f))
			}
			have[say(f)]--
		}
	}
	for _, f := range b {
		n := count[f.Kind]
		n[1]++
		count[f.Kind] = n
	}
	for k, n := range count {
		if n[1] < n[0] && k != FeatureValidation && k != FeatureCond {
			t.Errorf("%s: %d of kind %s, %d before", name, n[1], k, n[0])
		}
	}
	// Other tables' parts, byte for byte, unless they read the table.
	was, now := tableParts(t, before), tableParts(t, after)
	for part, x := range was {
		if bytes.Contains(x, []byte(`displayName="`+table+`"`)) || bytes.Contains(x, []byte(table+"[")) || bytes.Contains(x, []byte("Formula>")) {
			continue
		}
		if !bytes.Equal(x, now[part]) {
			t.Errorf("%s: %s changed:\n%s\n%s", name, part, x, now[part])
		}
	}
}

func tableParts(t *testing.T, data []byte) map[string][]byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	out := map[string][]byte{}
	for _, f := range zr.File {
		if strings.HasPrefix(f.Name, "xl/tables/") {
			r, err := f.Open()
			if err != nil {
				t.Fatal(err)
			}
			out[f.Name], _ = io.ReadAll(r)
			r.Close()
		}
	}
	return out
}
