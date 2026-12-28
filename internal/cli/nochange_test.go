package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/undo"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

func journalLine(t *testing.T, file, line, in string) string {
	t.Helper()
	args, err := words.Texts(line)
	if err != nil {
		t.Fatal(err)
	}
	args[slices.Index(args, "B")] = file
	var out bytes.Buffer
	if code := Main(args, strings.NewReader(in), &out, &out); code != 0 {
		t.Fatalf("%s: %d: %s", line, code, out.String())
	}
	return out.String()
}

func journalFile(t *testing.T, file string) []byte {
	t.Helper()
	data, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	return data
}

func journalEntries(t *testing.T, file string) int {
	t.Helper()
	l, err := undo.List(file)
	if err != nil {
		t.Fatal(err)
	}
	return len(l)
}

// An empty save cannot silently push even one change out, or leave a
// different file that undo will refuse. Try more than the journal holds.
func TestEmptySaves(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	for _, mode := range []string{"never", "always"} {
		for _, name := range []string{"S.xlsx", "S.csv"} {
			t.Run(mode+"/"+name, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", mode)
				file := filepath.Join(t.TempDir(), name)
				journalLine(t, file, "set B S!A1 Name S!A2 abc S!A3 def S!B1 Qty S!B2 1 S!B3 2", "")
				good := journalFile(t, file)
				journalLine(t, file, "set B S!B3 4", "")
				before := journalFile(t, file)
				lines := []string{
					"replace B absent other", "clear B S!H1:H99", "sort B S!A2:B3 B",
					"set B S!B3 4", "set B S!A2 abc", "write B S!B3",
					"do B 'replace absent other' 'sort S!A2:B3 B' 'clear S!Z9'",
					"do B 'set S!B3 5' 'clear S!Z9' 'set S!B3 4'",
					"do B 'set S!A2 xyz' 'set S!A2 abc'",
					`script B -e 'workbook.getWorksheet("S").getRange("Z9").clear("Contents")'`,
					`script B -e 'workbook.getWorksheet("S").getRange("B3").setValue(4)'`,
					`script B -e 'let a=workbook.getWorksheet("S").getRange("B3");a.setValue(9);a.getValue();a.setValue(4)'`,
				}
				if strings.HasSuffix(name, "xlsx") {
					lines = append(lines, "cond B S!A2 --clear", "validate B S!C9 --clear")
					lines = append(lines, `script B -e 'workbook.getWorksheet("S").getRange("Z9").clear()'`)
				}
				for i := range max(undo.Keep+1, 2*len(lines)) {
					checkEmptySave(t, file, before, 2, lines[i%len(lines)], i >= len(lines))
				}
				journalLine(t, file, "undo B", "")
				if !bytes.Equal(good, journalFile(t, file)) {
					t.Error("undo missed the real edit")
				}
			})
		}
	}
}

func checkEmptySave(t *testing.T, file string, before []byte, entries int, line string, isJSON bool) {
	t.Helper()
	send := ""
	if strings.HasPrefix(line, "write ") {
		send = "4\n"
	}
	cmd := line
	if isJSON {
		cmd += " --json"
	}
	out := journalLine(t, file, cmd, send)
	if strings.Contains(out, "undo with:") || strings.Contains(out, `"undo":`) {
		t.Errorf("%s: %s", cmd, out)
	}
	if isJSON {
		if !json.Valid([]byte(out)) || !strings.Contains(out, `"unchanged":true`) && !strings.Contains(out, `"saved":false`) {
			t.Errorf("%s: %s", cmd, out)
		}
	} else if !strings.Contains(out, "nothing changed") && !strings.Contains(out, "no changes") {
		t.Errorf("%s: %s", cmd, out)
	}
	if n := journalEntries(t, file); n != entries || !bytes.Equal(before, journalFile(t, file)) {
		t.Fatalf("%s: changed the file or its %d-entry history: %s", cmd, n, out)
	}
	name := filepath.Base(file)
	args, _ := words.Texts(line)
	step := HeldStep{JSON: isJSON, Args: append(args[:1], args[2:]...), Input: []byte(send)}
	if send == "" {
		step.Input = nil
	}
	start := xlsx.NewState(before)
	r, err := RunHeld(name, start, []HeldStep{step})
	if err != nil {
		t.Fatalf("%s held: %v", line, err)
	}
	report, err := r.Report()
	if r.After != start || err != nil || report != "" || !strings.Contains(strings.ReplaceAll(out, file, name), string(r.Said[0])) {
		t.Errorf("%s held: changed=%v, report=%q err=%v; on disk: %s", line, r.After != start, report, err, out)
	}
}

// Try each modifying command from the registry with a working
// journal too: even edits that write no values get exactly one place.
// A following no-match on that very file must leave the place intact.
func journalEdit(t *testing.T, file string, book []byte, line string, convert bool) {
	t.Helper()
	if err := os.WriteFile(file, book, 0600); err != nil {
		t.Fatal(err)
	}
	first, rest, two := strings.Cut(line, "; ")
	if !two {
		rest = first
	} else {
		journalLine(t, file, first, "")
	}
	dest := file
	if convert {
		dest = file + ".csv"
		if err := os.WriteFile(dest, []byte("old\n"), 0600); err != nil {
			t.Fatal(err)
		}
		rest = strings.Replace(rest, "out.csv", shellQuote(dest), 1)
	}
	before := journalFile(t, dest)
	n := journalEntries(t, dest)
	out := journalLine(t, file, rest, sightInput[rest])
	saved := journalFile(t, dest)
	if bytes.Equal(before, saved) || journalEntries(t, dest) != n+1 || strings.Contains(out, "nothing changed") {
		t.Fatalf("wanted a real edit: %s: %s", rest, out)
	}
	if convert {
		out = journalLine(t, file, rest, "")
	} else {
		out = journalLine(t, dest, "replace B not-a-value other", "")
	}
	if !bytes.Equal(saved, journalFile(t, dest)) || journalEntries(t, dest) != n+1 || !strings.Contains(out, "nothing changed") {
		t.Fatalf("empty edit after %s: %s", line, out)
	}
	journalLine(t, dest, "undo B", "")
	if !bytes.Equal(before, journalFile(t, dest)) {
		t.Fatalf("%s: undo did not restore the exact file", rest)
	}
}

func TestRepeatedLooks(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	for _, mode := range []string{"never", "always"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "S.xlsx")
			journalLine(t, file, "set B S!A1 Name S!A2 abc S!B1 Qty S!B2 1", "")
			for _, cmd := range []string{
				"set B S!B2 1.000000000001", "set B S!B2 =1", "set B S!B2 =2-1",
				"style B S!A2 bold", "view B S --freeze B2", "fmt B",
			} {
				n := journalEntries(t, file)
				out := journalLine(t, file, cmd, "")
				if journalEntries(t, file) != n+1 {
					t.Fatalf("lost %s: %s", cmd, out)
				}
				before := journalFile(t, file)
				out = journalLine(t, file, cmd, "")
				if !bytes.Equal(before, journalFile(t, file)) || journalEntries(t, file) != n+1 || !strings.Contains(out, "nothing changed") {
					t.Errorf("kept repeated %s: %s", cmd, out)
				}
			}
		})
	}
}

func TestHeldScriptCountsOwnWrites(t *testing.T) {
	r, err := RunHeld("book.xlsx", nil, []HeldStep{
		{Args: []string{"set", "S!A1", "5", "S!A2", "7", "S!C1", "1"}},
		{JSON: true, Args: []string{"script", "-e", `let s=workbook.getWorksheet("S");s.getRange("A2:A3").copyFrom(s.getRange("A1:A2"))`}},
	})
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(r.Said[1], []byte(`"cells_written":2`)) {
		t.Errorf("script: %s", r.Said[1])
	}
}

// No sheets stamp or prior save. The first rewrite by either editor
// would change the workbook's parts even without changing its cells.
func TestEmptyFirstSave(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	for _, mode := range []string{"never", "always"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			f := excelize.NewFile()
			defer f.Close()
			file := filepath.Join(t.TempDir(), "book.xlsx")
			for c, v := range map[string]any{"A1": "Key", "B1": "Units", "A2": "aa", "B2": 2, "B3": 3} {
				if err := f.SetCellValue("Sheet1", c, v); err != nil {
					t.Fatal(err)
				}
			}
			id, err := f.NewStyle(&excelize.Style{NumFmt: 2})
			if err != nil {
				t.Fatal(err)
			}
			if err := f.SetColStyle("Sheet1", "B", id); err != nil {
				t.Fatal(err)
			}
			if err := f.SaveAs(file); err != nil {
				t.Fatal(err)
			}
			before := journalFile(t, file)
			for _, line := range []string{
				"set B Sheet1!B2 2 Sheet1!A2 aa", "write B Sheet1!A2",
				"do B 'set Sheet1!B2 2' 'set Sheet1!A2 aa'",
				"copy B Sheet1!A1 Sheet1!A1", "note B Sheet1!D8 ''", "link B Sheet1!D8 ''",
				"view B Sheet1 --show 2:2 --show D:F", "sort B Sheet1!A2:B3 B", "clear B Sheet1!Z1",
				"replace B xyz abc",
				`script B -e 'let r=workbook.getWorksheet("Sheet1").getRange("B2");r.copyFrom(r)'`,
				`script B -e 'let r=workbook.getWorksheet("Sheet1").getRange("B2");r.setValue(2);r.getValue();r.setValues([[2]])'`,
			} {
				out := journalLine(t, file, line+" --json", "aa\t2\n")
				if !json.Valid([]byte(out)) || !strings.Contains(out, `"unchanged":true`) && !strings.Contains(out, `"saved":false`) ||
					!bytes.Equal(before, journalFile(t, file)) || journalEntries(t, file) != 0 {
					t.Fatalf("%s: %s", line, out)
				}
			}
			// An apparently identical last cell cannot hide another edit.
			journalLine(t, file, "do B 'set Sheet1!B3 5' 'set Sheet1!B2 2'", "")
			if journalEntries(t, file) != 1 || !strings.Contains(journalLine(t, file, "read B Sheet1!B3", ""), "5") {
				t.Fatal("lost the earlier line")
			}
			journalLine(t, file, "undo B", "")
			journalLine(t, file, `script B -e 'let s=workbook.getWorksheet("Sheet1");s.getRange("B3").setValue(5);s.getRange("B2").setValue(2)'`, "")
			if journalEntries(t, file) != 1 || !strings.Contains(journalLine(t, file, "read B Sheet1!B3", ""), "5") {
				t.Fatal("lost the earlier edit")
			}
		})
	}
}

// The first write after formatting must leave the cell as it stands, not
// just the way the editor would spell it on a second write.
func TestStyledEntries(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	for _, mode := range []string{"never", "always"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			dir := t.TempDir()
			file, csv := filepath.Join(dir, "S.xlsx"), filepath.Join(dir, "S.csv")
			if err := os.WriteFile(csv, []byte("Name,Qty\nabc,1\ndef,4\n"), 0600); err != nil {
				t.Fatal(err)
			}
			journalLine(t, file, "convert "+shellQuote(csv)+" B", "")
			journalLine(t, file, "fmt B", "")
			before, n := journalFile(t, file), journalEntries(t, file)
			for _, line := range []string{
				"set B S!B3 4", "write B S!B3", "query B 'SELECT Name, Qty FROM S' --into S!A1",
				"do B 'set S!B2 1' 'set S!B3 4'",
				"do B 'set S!B3 17' 'set S!B3 4'",
				`script B -e 'workbook.getWorksheet("S").getRange("A3:B3").setValues([["def",4]])'`,
			} {
				checkEmptySave(t, file, before, n, line, false)
				checkEmptySave(t, file, before, n, line, true)
			}
			// All three give 4, but they change the style, type or formula.
			for _, edit := range []struct {
				input   string
				kind    grid.Kind
				formula string
			}{
				{"400%", grid.Number, ""},
				{"4 --raw", grid.Text, ""},
				{"=4", grid.Number, "4"},
			} {
				out := journalLine(t, file, "set B S!B3 "+edit.input, "")
				wb, err := xlsx.ReadBytes(journalFile(t, file))
				if err != nil {
					t.Fatal(err)
				}
				c := wb.Sheet("S").Get(3, 2)
				if journalEntries(t, file) != n+1 || strings.Contains(out, "nothing changed") ||
					c.Kind != edit.kind || c.Formula != edit.formula || edit.input == "400%" && wb.FormatOf(&c).Kind != grid.Percent {
					t.Fatalf("lost %s: %+v, %s", edit.input, c, out)
				}
				journalLine(t, file, "undo B", "")
			}
		})
	}
}

func TestPutNumberBackOnFirstSave(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	t.Setenv("SHEETS_STREAM", "always")
	for _, rows := range []string{
		`<row r="1"><c r="A1" t="n"><v>1</v></c><c r="B1" t="n"><v>2</v></c></row>`,
		`<row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>`,
	} {
		before := modeBook(t, `fullCalcOnLoad="1"`, rows, "")
		file := filepath.Join(t.TempDir(), "fresh.xlsx")
		writeText(t, file, string(before))
		checkEmptySave(t, file, before, 0, "do B 'set Sheet1!A1 9' 'set Sheet1!A1 1'", false)
		journalLine(t, file, "do B 'set Sheet1!A1 9' 'set Sheet1!B1 3' 'set Sheet1!A1 1'", "")
		if journalEntries(t, file) != 1 || !strings.Contains(journalLine(t, file, "read B Sheet1!B1", ""), "3") {
			t.Fatal("lost a real change in the same row")
		}
	}
}
