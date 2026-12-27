package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/cache"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
)

// Check and the editors have to agree even if the XML stops between
// complete rows, and even if the edit is of a different sheet.
func TestDamageStopsEdits(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	src, dst := filepath.Join(dir, "good.xlsx"), filepath.Join(dir, "book.xlsx")
	if out, code := runCLI("", "set", src, "Stock!A1", "Item", "Stock!A2", "Pear", "Other!B1", "=1+1"); code != 0 {
		t.Fatal(out)
	}
	for _, how := range []string{"cut", "mismatch", "prefix", "twice"} {
		rewriteSheet(t, src, dst, func(sheet []byte) []byte {
			end := bytes.Index(sheet, []byte("</row>")) + len("</row>")
			switch how {
			case "cut":
				return sheet[:end]
			case "mismatch":
				return bytes.Replace(sheet, []byte("</row>"), []byte("</other>"), 1)
			case "prefix":
				sheet = bytes.Replace(sheet, []byte("<worksheet "), []byte("<x:worksheet "), 1)
				return bytes.Replace(sheet, []byte(" xmlns="), []byte(" xmlns:x="), 1)
			}
			return bytes.Join([][]byte{sheet[:end], sheet[bytes.Index(sheet, []byte("<row ")):]}, nil)
		})
		was, err := os.ReadFile(dst)
		if err != nil {
			t.Fatal(err)
		}
		if how == "twice" {
			// Make it large enough for the parsed cache without a large sheet.
			padded := append(make([]byte, cache.MinSize), was...)
			for range 2 {
				if wb, err := xlsx.ReadBytes(padded); err != nil || len(wb.Torn) == 0 {
					t.Fatalf("damage lost on a cached read: %v", err)
				}
			}
		}
		if out, code := runCLI("", "check", dst, "--json"); code != 1 || strings.Count(out, "Stock is damaged") != 1 || !strings.Contains(out, `"rule":"broken-rows"`) {
			t.Errorf("%s check: %d %s", how, code, out)
		}
		if out, code := runCLI("", "read", dst, "Stock!A1"); code != 0 || !strings.Contains(out, "Item") {
			t.Errorf("%s: cannot recover the first cell: %d %s", how, code, out)
		}
		st := xlsx.NewState(was)
		for _, editor := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", editor)
			for _, args := range [][]string{{"set", dst, "Stock!C1", "3"}, {"set", dst, "Other!C1", "4"}, {"check", dst, "--fix"}} {
				if out, code := runCLI("", args...); code != 1 || !strings.Contains(out, "Stock is damaged") {
					t.Errorf("%s %s %s: %d %s", how, editor, args, code, out)
				}
			}
			if _, err := RunHeld("book.xlsx", st, []HeldStep{{Args: []string{"style", "Other!A1", "bold"}}}); err == nil || !strings.Contains(err.Error(), "Stock is damaged") {
				t.Errorf("%s %s held: %v", how, editor, err)
			}
			if now, err := os.ReadFile(dst); err != nil || !bytes.Equal(now, was) {
				t.Fatalf("%s %s changed the file: %v", how, editor, err)
			}
		}
	}
}

// Try one edit of every kind, including the changes to parts of the
// package that need neither editor. No command may even start saving.
func TestDamageEveryCommand(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	t.Setenv("SHEETS_STREAM", "always")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if err := os.WriteFile(file, sightBook(t, "by hand"), 0644); err != nil {
		t.Fatal(err)
	}
	if out, code := runCLI("", "chart", "add", file, "Data!A1:C9", "--type", "bar", "--at", "H2"); code != 0 {
		t.Fatal(out)
	}
	rezip(t, file, func(name, part string) string {
		if name == "xl/worksheets/sheet3.xml" {
			return strings.Replace(part, "</row>", "</other>", 1)
		}
		return part
	})
	was, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	forms := []string{"validate B Data!D2:D9 --source '=Data!$A$2:$A$4'"}
	for _, c := range Commands() {
		switch c.Name {
		case "read", "info", "peek", "find", "chart list", "diff", "lint", "agent-docs", "functions", "convert", "render":
			continue // not an edit of the workbook
		case "chart set":
			forms = append(forms, "chart set B Data!H2 --title Units")
		case "chart delete":
			forms = append(forms, "chart delete B Data!H2")
		case "check":
			forms = append(forms, "check B --fix")
		default:
			if list := sightForms[c.Name]; len(list) > 0 {
				forms = append(forms, list[0])
			} else if form := sightExempt[c.Name][0]; form != "" {
				parts := strings.Split(form, "; ")
				forms = append(forms, parts[len(parts)-1])
			} else {
				t.Errorf("no example for %s", c.Name)
			}
		}
	}
	for _, form := range forms {
		args, err := words.Texts(form)
		if err != nil {
			t.Fatal(err)
		}
		for i, a := range args {
			if a == "B" {
				args[i] = file
				break
			}
		}
		if out, code := runCLI(sightInput[form], args...); code != 1 || !strings.Contains(out, "Away is damaged") {
			t.Errorf("%s: exit %d: %s", form, code, out)
		}
		if now, err := os.ReadFile(file); err != nil || !bytes.Equal(was, now) {
			t.Fatalf("%s changed the file: %v", form, err)
		}
	}
}

// Cut each kind of part from a workbook that reads, then check it before
// and after a structural edit that would otherwise rewrite its references.
func TestDamageOtherParts(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	src := filepath.Join(dir, "stock.xlsx")
	for _, args := range [][]string{
		{"write", src, "Stock!A1"}, {"table", "add", src, "Stock!A1:B4", "Fruit"},
		{"note", src, "Stock!A2", "Check this"},
		{"chart", "add", src, "Stock!A1:B4", "--type", "bar", "--at", "D1"},
	} {
		if out, code := runCLI("Name\tUnits\nPear\t2\nPlum\t5\nApple\t8\n", args...); code != 0 {
			t.Fatal(out)
		}
	}
	good := mustRead(t, src)
	for _, part := range []string{"[Content_Types].xml", "xl/tables/table1.xml", "xl/drawings/drawing1.xml", "xl/charts/chart1.xml", "xl/sharedStrings.xml", "xl/comments1.xml", "xl/worksheets/_rels/sheet1.xml.rels", "xl/drawings/vmlDrawing1.vml"} {
		t.Run(part, func(t *testing.T) {
			file := filepath.Join(dir, "broken.xlsx")
			if err := os.WriteFile(file, good, 0644); err != nil {
				t.Fatal(err)
			}
			found := false
			rezip(t, file, func(name, xml string) string {
				if name == part {
					found = true
					return xml[:strings.LastIndex(xml, "</")]
				}
				return xml
			})
			if !found {
				t.Fatal("part missing from test input")
			}
			was := mustRead(t, file)
			for _, mode := range []string{"always", "never"} {
				t.Setenv("SHEETS_STREAM", mode)
				for _, args := range [][]string{{"check", file, "--json"}, {"rows", "insert", file, "Stock!3", "-n", "2"}, {"set", file, "Stock!B4", "3"}, {"fmt", file}, {"check", file, "--fix"}} {
					if out, code := runCLI("", args...); code != 1 || !strings.Contains(out, part+" is damaged") {
						t.Errorf("%s %s: %d %.400s", mode, args, code, out)
					}
					if !bytes.Equal(was, mustRead(t, file)) {
						t.Fatalf("%v changed file", args)
					}
				}
			}
		})
	}
}
