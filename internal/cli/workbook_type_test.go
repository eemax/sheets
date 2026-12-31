package cli

import (
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

const manifest = "[Content_Types].xml"

func TestNewWorkbookProperties(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for ext, want := range map[string]string{
		".xlsx": excelize.ContentTypeSheetML,
		".XLSM": excelize.ContentTypeMacro,
		".xltm": excelize.ContentTypeTemplateMacro,
		".xltx": excelize.ContentTypeTemplate,
	} {
		for _, cmd := range []string{"set", "write", "convert"} {
			t.Run(cmd+ext, func(t *testing.T) {
				dir := t.TempDir()
				name := "new" + ext
				file := filepath.Join(dir, name)
				check := func(data []byte) {
					t.Helper()
					parts, _ := partsOf(t, data)
					if !strings.Contains(parts[manifest], `ContentType="`+want+`"`) {
						t.Errorf("wrong workbook type: %s", parts[manifest])
					}
					app, core := parts["docProps/app.xml"], parts["docProps/core.xml"]
					if !strings.Contains(app, "<Application>sheets</Application>") || !strings.Contains(core, "coreProperties") ||
						strings.Contains(core, "creator") || strings.Contains(core, "modified") || strings.Contains(core, "created") {
						t.Errorf("unexpected document properties: %s %s", app, core)
					}
				}
				args := []string{cmd, file, "A1", "5"}
				input := ""
				held, step := name, HeldStep{Args: []string{cmd, "A1", "5"}}
				var start *xlsx.State
				switch cmd {
				case "write":
					args = args[:3]
					input = "a\tb\n5\t3\n"
					step.Args, step.Input = step.Args[:2], []byte(input)
				case "convert":
					held = "data.csv"
					csv := filepath.Join(dir, held)
					data := []byte("a,b\n5,3\n")
					if err := os.WriteFile(csv, data, 0600); err != nil {
						t.Fatal(err)
					}
					args, step.Args, start = []string{cmd, csv, file}, []string{cmd, name}, xlsx.NewState(data)
				}
				if out, code := runCLI(input, args...); code != 0 {
					t.Fatal(out)
				}
				check(mustRead(t, file))
				if out, code := runCLI("", "check", file); code != 0 {
					t.Errorf("check: %d %s", code, out)
				}
				run, err := RunHeld(held, start, []HeldStep{step})
				if err != nil {
					t.Fatal(err)
				}
				if cmd == "convert" {
					check(run.Made[0][name])
				} else {
					data, err := run.After.Data()
					if err != nil {
						t.Fatal(err)
					}
					check(data)
				}
			})
		}
	}
}

func TestCheckWorkbookType(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	file := filepath.Join(dir, "data.xlsx")
	if out, code := runCLI("", "set", file, "A1", "5"); code != 0 {
		t.Fatal(out)
	}
	good := mustRead(t, file)
	for _, tc := range []struct{ name, want string }{
		{"bad.xlsm", "extension .xlsx"},
		{"macro.xlsx", "extension .xlsm"},
		{"missing.xlsx", "no list of content types"},
		{"untyped.xlsx", "no workbook content type"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			parts, order := partsOf(t, good)
			switch tc.name {
			case "macro.xlsx":
				parts[manifest] = strings.Replace(parts[manifest], excelize.ContentTypeSheetML, excelize.ContentTypeMacro, 1)
			case "missing.xlsx":
				order = slices.DeleteFunc(order, func(s string) bool { return s == manifest })
			case "untyped.xlsx":
				parts[manifest] = strings.Replace(parts[manifest], "/xl/workbook.xml", "/xl/other.xml", 1)
			}
			data := zipOf(t, parts, order)
			bad := filepath.Join(dir, tc.name)
			if err := os.WriteFile(bad, data, 0600); err != nil {
				t.Fatal(err)
			}
			if out, code := runCLI("", "check", bad, "--json"); code != 1 || !strings.Contains(out, "will-not-open") || !strings.Contains(out, tc.want) {
				t.Errorf("check: %d %s", code, out)
			}
			run, err := RunHeld(tc.name, xlsx.NewState(data), []HeldStep{{Args: []string{"check"}}})
			if err != nil || !run.Failed[0] || !strings.Contains(string(run.Said[0]), tc.want) {
				t.Errorf("held check: %v %v", run, err)
			}
		})
	}
}

// A template's author and dates belong to it; editing a workbook is not
// creating one, even when the whole file goes through the full editor.
func TestKeepWorkbookProperties(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "existing.xlsm")
	if out, code := runCLI("", "set", file, "A1", "1"); code != 0 {
		t.Fatal(out)
	}
	parts, order := partsOf(t, mustRead(t, file))
	const core = "docProps/core.xml"
	parts[core] = `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Team</dc:creator></cp:coreProperties>`
	const project, rels = "xl/vbaProject.bin", "xl/_rels/workbook.xml.rels"
	parts[project] = "inert payload"
	parts[rels] = strings.Replace(parts[rels], "</Relationships>", `<Relationship Id="rId100" Target="vbaProject.bin" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject"/></Relationships>`, 1)
	parts[manifest] = strings.Replace(parts[manifest], "</Types>", `<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`, 1)
	data := zipOf(t, parts, append(order, project))
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		if err := os.WriteFile(file, data, 0600); err != nil {
			t.Fatal(err)
		}
		if out, code := runCLI("", "set", file, "A1", "2"); code != 0 {
			t.Fatal(out)
		}
		now, _ := partsOf(t, mustRead(t, file))
		if now[core] != parts[core] || now[project] != parts[project] || !strings.Contains(now[manifest], excelize.ContentTypeMacro) {
			t.Errorf("%s: core properties, project or workbook type changed", mode)
		}
	}
}
