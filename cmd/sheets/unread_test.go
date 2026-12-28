package main

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// withParts is a workbook with its parts as edit gives them; those broken names keep a
// checksum that is not theirs.
func withParts(t *testing.T, data []byte, broken string, edit func(name, part string) string) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	put := func(f *zip.File) error {
		if f.Name == broken {
			h := f.FileHeader
			h.CRC32++
			from, err := f.OpenRaw()
			if err != nil {
				return err
			}
			w, err := zw.CreateRaw(&h)
			if err == nil {
				_, err = io.Copy(w, from)
			}
			return err
		}
		r, err := f.Open()
		if err != nil {
			return err
		}
		defer r.Close()
		b, err := io.ReadAll(r)
		if err != nil {
			return err
		}
		w, err := zw.Create(f.Name)
		if err == nil {
			_, err = io.WriteString(w, edit(f.Name, string(b)))
		}
		return err
	}
	for _, f := range zr.File {
		if err := put(f); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// madeBook is a workbook sheets made: a table, a chart and a note.
func madeBook(t *testing.T, dir string) []byte {
	t.Helper()
	if err := os.WriteFile(filepath.Join(dir, "in.csv"), []byte("Item,Units\npen,1\nink,2\ncup,3\nmap,4\nbag,5\nhat,6\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, args := range [][]string{
		{"write", "made.xlsx", "S!A1", "-i", "in.csv"},
		{"table", "add", "made.xlsx", "S!A1:B7", "Stock"},
		{"chart", "add", "made.xlsx", "S!A1:B7"},
		{"note", "made.xlsx", "S!A1", "what there is"},
	} {
		if o := sheetsRun(t, dir, args...); !o.ok {
			t.Fatalf("%v: %s", args, o.out)
		}
	}
	data, err := os.ReadFile(filepath.Join(dir, "made.xlsx"))
	if err != nil {
		t.Fatal(err)
	}
	return data
}

// A cell that names a text the file does not have is unknown, not empty: every command
// says which, and a text added later is not taken for the one that is missing.
func TestTextsNotThere(t *testing.T) {
	dir := t.TempDir()
	made := madeBook(t, dir)
	for _, c := range []struct{ name, more string }{{"plain", ""}, {"odd", "<!DOCTYPE worksheet>"}} {
		for _, mode := range []string{"never", "always"} {
			t.Run(c.name+", streaming "+mode, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", mode)
				// The texts are eight; ink is the fourth. The ninth would be the next one added.
				data := withParts(t, made, "", func(name, part string) string {
					if !strings.HasPrefix(name, "xl/worksheets/sheet") {
						return part
					}
					now := strings.Replace(part, `<c r="A3" t="s"><v>3</v>`, `<c r="A3" t="s"><v>8</v>`, 1)
					if now == part {
						t.Fatalf("no such cell: %s", part)
					}
					return strings.Replace(now, "<worksheet", c.more+"<worksheet", 1)
				})
				if err := os.WriteFile(filepath.Join(dir, "gap.xlsx"), data, 0o644); err != nil {
					t.Fatal(err)
				}
				for _, getter := range []string{"getFormula()", "getFormulas()", "getVisibleView().getFormulas()"} {
					script := `const s=workbook.getWorksheet("S"); s.getRange("A3").` + getter + `; s.getRange("B3").clear()`
					o := sheetsRun(t, dir, "script", "gap.xlsx", "-e", script)
					if o.ok || !strings.Contains(o.out, "unknown values: S!A3") || !strings.Contains(o.out, "--leave-out-unknown") {
						t.Errorf("%s after a missing text: %s", getter, o.out)
					}
				}
				const said = "warning: gap.xlsx: 1 cell holds what cannot be read (the number of a text the file does not have), and is unknown, not empty: S!A3"
				for _, args := range [][]string{
					{"read", "gap.xlsx"},
					{"set", "gap.xlsx", "S!D30", "a new text"},
					{"read", "gap.xlsx"},
					{"set", "gap.xlsx", "S!D31", "=COUNTBLANK(A1:A7)"},
					{"do", "gap.xlsx", "read S!A1:B2", "set S!D32 1"},
					{"do", "gap.xlsx", "set S!D33 2", "style S!D33 bold", "set S!D34 =D33+1", "style S!D34 italic", "read S!D34"},
				} {
					o := sheetsRun(t, dir, args...)
					if !o.ok || strings.Count(o.out, said) != 1 {
						t.Errorf("%v: worked %v, want once %q:\n%s", args, o.ok, said, o.out)
					}
				}
				if o := sheetsRun(t, dir, "read", "gap.xlsx", "S!A3:B3"); !strings.Contains(o.out, "?") || strings.Contains(o.out, "a new text") {
					t.Errorf("the cell is not unknown any more:\n%s", o.out)
				}
				if o := sheetsRun(t, dir, "set", "gap.xlsx", "S!A3", "ink"); !o.ok {
					t.Error(o.out)
				}
				if o := sheetsRun(t, dir, "read", "gap.xlsx"); strings.Contains(o.out, "warning") || !strings.Contains(o.out, "ink") {
					t.Errorf("a value typed there does not mend it:\n%s", o.out)
				}
			})
		}
	}
	data := withParts(t, made, "", func(name, part string) string {
		if name == "xl/sharedStrings.xml" {
			return strings.Replace(part[:strings.Index(part, "<si>")]+"</sst>", `uniqueCount="8"`, `uniqueCount="0"`, 1)
		}
		return part
	})
	if err := os.WriteFile(filepath.Join(dir, "none.xlsx"), data, 0o644); err != nil {
		t.Fatal(err)
	}
	if o := sheetsRun(t, dir, "read", "none.xlsx"); !strings.Contains(o.out, "8 cells hold what cannot be read (the number of a text the file does not have), and are unknown, not empty: S!A1, S!B1, S!A2, S!A3, S!A4 and 3 more") {
		t.Error(o.out)
	}
}

// A part whose checksum is wrong is not read as if nothing were the matter: the command
// names the part and can only recover cells, never save an edit.
func TestPartsNotWhole(t *testing.T) {
	dir := t.TempDir()
	made := madeBook(t, dir)
	for part, refused := range map[string]bool{
		"xl/worksheets/sheet1.xml":            true,
		"xl/workbook.xml":                     true,
		"xl/_rels/workbook.xml.rels":          true,
		"xl/styles.xml":                       true,
		"xl/sharedStrings.xml":                true,
		"xl/worksheets/_rels/sheet1.xml.rels": false,
		"xl/tables/table1.xml":                false,
		"xl/drawings/drawing1.xml":            false,
		"xl/charts/chart1.xml":                false,
		"xl/comments1.xml":                    false,
	} {
		data := withParts(t, made, part, func(_, b string) string { return b })
		if bytes.Equal(data, made) {
			t.Fatalf("%s is not there", part)
		}
		for _, args := range [][]string{{"read", "bad.xlsx"}, {"check", "bad.xlsx"}, {"set", "bad.xlsx", "S!B2", "7"}} {
			if err := os.WriteFile(filepath.Join(dir, "bad.xlsx"), data, 0o644); err != nil {
				t.Fatal(err)
			}
			o := sheetsRun(t, dir, args...)
			if !strings.Contains(o.out, part+" is not what was once saved (its checksum is wrong)") || o.ok != (args[0] == "read" && !refused) {
				t.Errorf("%v with a broken %s: worked %v:\n%s", args, part, o.ok, o.out)
			}
		}
	}
}
