package cli

import (
	"path/filepath"
	"strings"
	"testing"
)

// What sheets says of a workbook is all there is to say, and is said once.

// A sheet whose rows are broken is an error to check, by its name, and is not edited.
func TestCheckNamesADamagedSheet(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.xlsx")
	sheetsRun(t, "never", "Name,N\nAda,1\nBo,2\n", "write", path, "Our prices", "--from", "csv")
	if said := sheetsRun(t, "never", "", "check", path); strings.Contains(said, "damaged") {
		t.Errorf("a sound workbook: %s", said)
	}
	rezip(t, path, func(name, part string) string {
		if name == "xl/worksheets/sheet1.xml" {
			return strings.Replace(part, "</row></sheetData>", "</sheetData>", 1)
		}
		return part
	})
	if said, _ := sheetsRefuse("never", "check", path); !strings.Contains(said, "error ") || !strings.Contains(said, "'Our prices' is damaged") {
		t.Errorf("a row that does not end: %s", said)
	}
	for _, editor := range []string{"always", "never"} {
		if said, err := sheetsRefuse(editor, "set", path, "Our prices!B2", "5"); err == nil {
			t.Errorf("SHEETS_STREAM=%s edits it: %s", editor, said)
		}
	}
}

// A filter over formulas that refer to each other works results out for itself and as
// it saves: that nobody can compute them is said once.
func TestCircularIsSaidOnce(t *testing.T) {
	for _, editor := range []string{"always", "never"} {
		path := filepath.Join(t.TempDir(), "a.xlsx")
		sheetsRun(t, "never", "N,V\n1,=B3\n2,=B2\n3,5\n", "write", path, "S", "--from", "csv")
		said := sheetsRun(t, editor, "", "filter", path, "S", "N > 1")
		if n := strings.Count(said, "circular reference"); n != 1 {
			t.Errorf("SHEETS_STREAM=%s says it %d times:\n%s", editor, n, said)
		}
	}
}

// Text typed among a chart's figures is drawn as 0 by Excel, which nobody meant: it is said.
func TestTextUnderAChartIsSaid(t *testing.T) {
	for _, editor := range []string{"always", "never"} {
		path := filepath.Join(t.TempDir(), "a.xlsx")
		sheetsRun(t, "never", "Name,Units\nAda,10\nBo,20\nCy,5\n", "write", path, "S", "--from", "csv")
		sheetsRun(t, "never", "", "chart", "add", path, "S", "--type", "column", "--title", "Bo sells most")
		said := sheetsRun(t, editor, "", "set", path, "S!B4", "n/a")
		if !strings.Contains(said, "Cy 5 → text; S!B4 holds text now, which Excel draws as 0") {
			t.Errorf("SHEETS_STREAM=%s says:\n%s", editor, said)
		}
		if said := sheetsRun(t, editor, "", "set", path, "S!B3", "21"); strings.Contains(said, "holds text") {
			t.Errorf("SHEETS_STREAM=%s says it again of another cell:\n%s", editor, said)
		}
	}
}

// A cell that holds no value, and no formula either, is no formula to convert.
func TestConvertSaysWhatIsNoValue(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, "a.xlsx")
	sheetsRun(t, "never", "Name,N\nAda,1\nBo,2\n", "write", path, "S", "--from", "csv")
	rezip(t, path, func(name, part string) string {
		if name == "xl/worksheets/sheet1.xml" {
			return strings.Replace(part, "<v>2</v></c></row></sheetData>", "<v>two</v></c></row></sheetData>", 1)
		}
		return part
	})
	if said, _ := sheetsRefuse("never", "convert", path, filepath.Join(dir, "a.csv")); !strings.Contains(said, "1 cell that is no value (B3)") {
		t.Errorf("it is not refused:\n%s", said)
	}
	said := sheetsRun(t, "never", "", "convert", path, filepath.Join(dir, "a.csv"), "--leave-out-unknown")
	if strings.Contains(said, "1 formula") || !strings.Contains(said, "1 cell that is no value, left empty: B3") {
		t.Errorf("it says:\n%s", said)
	}
	if said, _ := sheetsRefuse("never", "check", path); strings.Contains(said, "no problems") || strings.Count(said, "S!B3") != 1 {
		t.Errorf("check says:\n%s", said)
	}
}
