package cli

import (
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// modeBook starts with stored results, as a file saved by Excel would.
// Nothing asks for a recalculation on open.
func modeBook(t *testing.T, settings, rows, other string) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if i, err := f.NewStyle(&excelize.Style{NumFmt: 1}); err != nil || i != 1 {
		t.Fatalf("style %d: %v", i, err)
	}
	if _, err := f.NewSheet("Other"); err != nil {
		t.Fatal(err)
	}
	b, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	parts, order := partsOf(t, b.Bytes())
	p := "xl/workbook.xml"
	w := regexp.MustCompile(`(?s)<calcPr\b[^>]*/>|<calcPr\b[^>]*>.*?</calcPr>`).ReplaceAllString(parts[p], "")
	parts[p] = strings.Replace(w, "</workbook>", "<calcPr "+settings+"/></workbook>", 1)
	for name, xml := range map[string]string{"sheet1": rows, "sheet2": other} {
		p = "xl/worksheets/" + name + ".xml"
		parts[p] = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>` + xml + "</sheetData></worksheet>"
	}
	return zipOf(t, parts, order)
}

func TestExcelCalculations(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			p := filepath.Join(t.TempDir(), "book.xlsx")
			run := func(cmd string, args ...string) string {
				t.Helper()
				got, code := runCLI("", append([]string{cmd, p}, args...)...)
				if code != 0 || strings.Contains(got, "Excel cannot compute") || strings.Contains(got, "they have no stored result") {
					t.Errorf("%s %v: %d: %s", cmd, args, code, got)
				}
				return got
			}
			want := func(s string, subs ...string) {
				t.Helper()
				for _, sub := range subs {
					if !strings.Contains(s, sub) {
						t.Errorf("want %q in %s", sub, s)
					}
				}
			}
			parts := func() map[string]string { ps, _ := partsOf(t, mustRead(t, p)); return ps }
			const sheet = "xl/worksheets/sheet1.xml"
			t.Run("what-if", func(t *testing.T) {
				b := modeBook(t, "", `<row r="1"><c r="B1"><f>C1*D1</f><v>6</v></c><c r="C1"><v>2</v></c><c r="D1"><v>3</v></c></row>
<row r="2"><c r="A2"><v>10</v></c><c r="B2"><f t="dataTable" ref="B2:B3" r1="C1"/><v>30</v></c></row>
<row r="3"><c r="A3"><v>20</v></c><c r="B3"><v>60</v></c></row>
<row r="4"><c r="B4"><f>SUM(B2:B3)</f><v>90</v></c></row>`, `<row r="1"><c r="A1"><f>Sheet1!B4*2</f><v>180</v></c><c r="B1"><f>INDIRECT("Sheet1!B3")</f><v>60</v></c><c r="C1"><f>Sheet1!B3</f><v>60</v></c><c r="D1"><f>2+2</f><v>4</v></c></row>`)
				writeText(t, p, string(b))
				for _, input := range []string{"C1", "A2", "D1"} {
					writeText(t, p, string(b))
					for range 2 {
						want(run("read", "Sheet1", "--formulas"), "what-if data table B2:B3", "=SUM(B2:B3)")
						want(run("read", "Sheet1"), "2\t10\t30", "3\t20\t60", "4\t\t90")
						want(run("read", "Other"), "1\t180\t60\t60\t4")
						want(run("check"), "what-if data table", "B2:B3")
						run("set", "Sheet1!G1", "hello")
					}
					want(run("set", "Sheet1!"+input, "5"), "what-if data table")
					want(run("read", "Sheet1"), "3\t20\t?", "4\t\t?")
					want(run("read", "Other"), "1\t?\t?\t?\t4")
					want(run("check", "Sheet1!B3"), "what-if data table")
					want(run("check", "Other!A1"), "Sheet1!B2", "what-if data table")
					want(run("check", "Other!B1"), "Sheet1!B3", "what-if data table")
				}
				ps := parts()
				want(ps[sheet], `t="dataTable"`, `ref="B2:B3"`, `r1="C1"`, "<v>10</v>")
				for _, part := range []string{sheet, "xl/worksheets/sheet2.xml"} {
					if regexp.MustCompile(`<v>(30|60|90|180)</v>`).MatchString(ps[part]) {
						t.Errorf("old result: %s", ps[part])
					}
				}
				run("set", "Sheet1!E1", "=B3+1")
				want(run("check", "Sheet1!E1"), "what-if data table")
			})
			t.Run("precision", func(t *testing.T) {
				b := modeBook(t, `fullPrecision="0"`, `<row r="1"><c r="A1" s="1"><v>1.4</v></c><c r="B1" s="1"><v>1.4</v></c><c r="C1" s="1"><f>A1+B1</f><v>2</v></c></row>`, `<row r="1"><c r="A1"><f>Sheet1!C1*2</f><v>4</v></c></row>`)
				writeText(t, p, string(b))
				want(run("read", "Sheet1!C1"), "1\t2")
				want(run("read", "Other"), "1\t4")
				run("check", "--fix")
				want(parts()[sheet], "<v>2</v>")
				want(run("set", "Sheet1!A1", "1.3"), "precision as displayed")
				want(run("check", "Other!A1"), "precision as displayed")
				want(run("read", "Other"), "1\t?")
				if ps := parts(); strings.Contains(ps[sheet], "</f><v>") || strings.Contains(ps["xl/worksheets/sheet2.xml"], "</f><v>") {
					t.Errorf("false result %s", ps[sheet])
				}
			})
			t.Run("iteration", func(t *testing.T) {
				b := modeBook(t, `iterate="true" iterateCount="90"`, `<row r="1"><c r="A1"><f>B1+1</f><v>2</v></c><c r="B1"><f>A1/2</f><v>1</v></c><c r="C1"><v>3</v></c><c r="D1"><f>C1+A1</f><v>5</v></c><c r="E1"><f>C1*2</f><v>6</v></c></row>`, "")
				writeText(t, p, string(b))
				run("check", "--fix")
				want(run("read", "Sheet1"), "1\t2\t1\t3\t5\t6")
				want(run("set", "Sheet1!C1", "4"), "iterative calculation")
				want(run("read", "Sheet1"), "1\t2\t1\t4\t?\t8")
				want(run("check", "Sheet1!D1"), "iterative calculation", "Sheet1!A1")
				want(parts()[sheet], "<v>2</v>", "<v>1</v>")
				if strings.Contains(parts()[sheet], "<v>5</v>") {
					t.Error("stale dependent")
				}
				run("set", "Sheet1!A1", "8")
				want(run("read", "Sheet1"), "1\t8\t4\t4\t12\t8")
			})
		})
	}
}

func TestCachedModes(t *testing.T) {
	b := modeBook(t, `iterate="1" fullPrecision="false"`, `<row r="1"><c r="A1"><f>A1/2</f><v>0</v></c></row>`, "")
	wb, err := xlsx.ReadBytes(b)
	if err != nil {
		t.Fatal(err)
	}
	out, err := wb.MarshalBinary()
	if err != nil {
		t.Fatal(err)
	}
	wb.Iterate, wb.PrecisionAsDisplayed = false, false
	if err = wb.UnmarshalBinary(out); err != nil || !wb.Iterate || !wb.PrecisionAsDisplayed || wb.Sheets[0].Get(1, 1).Pending {
		t.Errorf("lost calculation settings in cache: %v", err)
	}
}

// A held workbook, first read in pieces, then asked again after an edit,
// must not use the cached result through a shorter route than a file's.
func TestHeldExcelCalculations(t *testing.T) {
	for _, test := range []struct {
		name, settings, rows, reason string
	}{
		{"table", "", `<row r="1"><c r="A1"><v>3</v></c><c r="B1"><v>8</v></c><c r="C1"><f>A1*B1</f><v>24</v></c></row>
<row r="2"><c r="B2"><f t="dataTable" ref="B2:C3" dt2D="1" r1="A1" r2="B1"/><v>24</v></c><c r="C2"><v>30</v></c></row>
<row r="3"><c r="C3"><v>60</v></c></row>`, "what-if data table"},
		{"precision", `fullPrecision="false"`, `<row r="1"><c r="A1"><v>3</v></c></row><row r="3"><c r="C3"><f>A1/2</f><v>1.5</v></c></row>`, "precision as displayed"},
		{"loop", `iterate="1"`, `<row r="1"><c r="A1"><v>3</v></c></row><row r="3"><c r="C3"><f>(A1+C3)/2</f><v>3</v></c></row>`, "iterative calculation"},
	} {
		t.Run(test.name, func(t *testing.T) {
			b := modeBook(t, test.settings, test.rows, `<row r="1"><c r="A1"><f>Sheet1!C3+1</f><v>61</v></c></row>`)
			st := xlsx.NewState(b)
			st.BeginReading()
			st.Warm()
			check := func(st *xlsx.State) {
				wb, err := st.Cells()
				if err != nil {
					t.Fatal(err)
				}
				if v := wb.Value(wb.Sheet("Other"), 1, 1); v == nil || !v.Pending {
					t.Fatalf("unexpected result: %+v", v)
				}
				if why, _ := xlsx.WhyUnknown(wb, "Other", 1, 1, st.Acyclic); !strings.Contains(why, test.reason) {
					t.Errorf("why: %s", why)
				}
				if test.name == "table" {
					if c := wb.Value(wb.Sheet("Sheet1"), 3, 2); c == nil || !c.Pending {
						t.Errorf("missing table result: %+v", c)
					}
				}
			}
			wb, err := st.Cells()
			if err != nil {
				t.Fatal(err)
			}
			if v := wb.Value(wb.Sheet("Other"), 1, 1); v == nil || v.Pending || v.Num != 61 {
				t.Fatalf("lost stored result: %+v", v)
			}
			got, err := RunHeld("book.xlsx", st, []HeldStep{{Args: []string{"set", "Sheet1!A1", "7"}}, {Args: []string{"set", "Other!A2", "=A1*2"}}, {Args: []string{"read", "Other"}}})
			if err != nil {
				t.Fatal(err)
			}
			if !strings.Contains(string(got.Said[2]), "1\t?\n2\t?") {
				t.Errorf("%s", got.Said[2])
			}
			check(got.After)
			out, err := got.After.Data()
			if err != nil {
				t.Fatal(err)
			}
			check(xlsx.NewState(out))
			parts, _ := partsOf(t, out)
			if strings.Contains(parts["xl/worksheets/sheet2.xml"], "<v>61</v>") {
				t.Error("stale dependent in saved file")
			}
			if test.name == "table" {
				if x := parts["xl/worksheets/sheet1.xml"]; !strings.Contains(x, "dataTable") || strings.Contains(x, "<v>30</v>") || strings.Contains(x, "<v>60</v>") {
					t.Errorf("table: %s", x)
				}
			}
		})
	}
}

func TestExcelResultProvenance(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	const rows = `<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1/2</f><v>2</v></c></row>`
	p := filepath.Join(t.TempDir(), "book.xlsx")
	run := func(cmd string, args ...string) string {
		t.Helper()
		out, code := runCLI("", append([]string{cmd, p}, args...)...)
		if code != 0 {
			t.Fatal(out)
		}
		return out
	}
	for _, flag := range []string{"0", "1"} {
		writeText(t, p, string(modeBook(t, `fullPrecision="0" fullCalcOnLoad="`+flag+`"`, rows, "")))
		if got := run("read", "Sheet1!B1"); strings.Contains(got, "1\t?") != (flag == "1") {
			t.Fatal(got)
		}
	}
	writeText(t, p, string(modeBook(t, `fullPrecision="0"`, rows, "")))
	run("set", "Sheet1!G1", "hello")
	if got := run("read", "Sheet1!B1"); !strings.Contains(got, "1\t2") {
		t.Fatal(got)
	}
	parts, order := partsOf(t, mustRead(t, p))
	const props = "docProps/custom.xml"
	if !strings.Contains(parts[props], "v3 ") {
		t.Fatal("missing stamp")
	}
	parts[props] = strings.Replace(parts[props], "v3 ", "v2 ", 1)
	writeText(t, p, string(zipOf(t, parts, order)))
	run("fmt")
	if got := run("read", "Sheet1!B1"); !strings.Contains(got, "1\t?") {
		t.Fatal(got)
	}
}

func TestSeparateDataTables(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	p := filepath.Join(t.TempDir(), "book.xlsx")
	b := modeBook(t, "", `<row r="1"><c r="A1"><f>D1+E1</f><v>5</v></c><c r="B1"><v>8</v></c><c r="D1"><v>2</v></c><c r="E1"><v>3</v></c></row>
<row r="2"><c r="A2"><v>7</v></c><c r="B2"><f t="dataTable" ref="B2" dt2D="1" r1="D1" r2="E1"/><v>15</v></c></row>
<row r="4"><c r="B4"><v>6</v></c><c r="D4"><v>1</v></c></row>
<row r="5"><c r="A5"><f>D4*2</f><v>2</v></c><c r="B5"><f t="dataTable" ref="B5" dtr="1" r1="D4"/><v>12</v></c></row>`, "")
	for _, at := range []string{"D1", "E1", "B1", "A2", "D4", "B4", "G1"} {
		writeText(t, p, string(b))
		if out, code := runCLI("", "set", p, "Sheet1!"+at, "42"); code != 0 {
			t.Fatal(out)
		}
		wb, err := xlsx.ReadBytes(mustRead(t, p))
		if err != nil {
			t.Fatal(err)
		}
		s := wb.Sheets[0]
		if s.Get(2, 2).Pending != (at[1] <= '2' && at != "G1") || s.Get(5, 2).Pending != (at[1] == '4') {
			t.Errorf("%s: B2=%+v B5=%+v", at, s.Get(2, 2), s.Get(5, 2))
		}
	}
}

func TestImportedWhatIf(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	const rows = `<row r="1"><c r="B1"><f>C1*D1</f><v>6</v></c><c r="C1"><v>2</v></c><c r="D1"><v>3</v></c></row>
<row r="2"><c r="A2"><v>10</v></c><c r="B2"><f t="dataTable" ref="B2:B3" r1="C1"/><v>30</v></c></row>
<row r="3"><c r="A3"><v>20</v></c><c r="B3"><v>60</v></c></row>
<row r="4"><c r="B4"><f>SUM(B2:B3)</f><v>90</v></c></row>`
	for _, flag := range []string{"0", "1"} {
		dir := t.TempDir()
		src, dst := filepath.Join(dir, "from.xlsx"), filepath.Join(dir, "to.xlsx")
		writeText(t, src, string(modeBook(t, `fullCalcOnLoad="`+flag+`"`, rows, "")))
		writeText(t, dst, string(modeBook(t, "", rows, "")))
		run := func(args ...string) {
			t.Helper()
			if out, code := runCLI("", args...); code != 0 {
				t.Fatal(out)
			}
		}
		check := func(changed bool) {
			t.Helper()
			wb, err := xlsx.ReadBytes(mustRead(t, dst))
			if err != nil {
				t.Fatal(err)
			}
			for _, name := range []string{"Sheet1", "Arrived"} {
				for r := 2; r <= 4; r++ {
					v := wb.Sheet(name).Get(r, 2)
					pending := name == "Arrived" && (changed || flag == "1")
					if v.Pending != pending || !pending && v.Num != float64(30*(r-1)) {
						t.Errorf("flag %s after input edit %t: %s!B%d = %+v", flag, changed, name, r, v)
					}
				}
			}
		}
		run("set", dst, "Sheet1!G1", "hello")
		run("sheet", "copy", dst, "Sheet1", "Arrived", "--from", src)
		check(false)
		run("set", dst, "Arrived!D1", "8")
		check(true)
	}
}

func TestKeptBlankResults(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	const rows = `<row r="1"><c r="A1" t="str"><v>Name</v></c><c r="B1" t="str"><v>Excel</v></c><c r="C1" t="str"><v>Writer</v></c></row>
<row r="2"><c r="A2" t="str"><v>Paper</v></c><c r="B2" t="str"><f>IF(D2>2,"big","")</f><v/></c><c r="C2"><f>IF(D2>2,"big","")</f><v></v></c><c r="D2"><v>1</v></c><c r="E2"><f>D2+1</f></c></row>`
	data := modeBook(t, `fullPrecision="0"`, rows, "")
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, cmd := range [][]string{{"fmt"}, {"style", "Sheet1!A2", "bold"}, {"replace", "Paper", "Card"}, {"do", "style Sheet1!B2 bold", "set Sheet1!D3 1"}} {
			t.Run(mode+"/"+cmd[0], func(t *testing.T) {
				p := filepath.Join(t.TempDir(), "blank.xlsx")
				writeText(t, p, string(data))
				run := func(args ...string) string {
					t.Helper()
					out, code := runCLI("", append([]string{args[0], p}, args[1:]...)...)
					if code != 0 {
						t.Fatal(out)
					}
					return out
				}
				if out := run(cmd...); !strings.Contains(out, "0 new unknowns") {
					t.Fatal(out)
				}
				if out := run("check"); !strings.Contains(out, "2 stored and vouched for, 1 missing") {
					t.Fatal(out)
				}
				if cmd[0] == "fmt" {
					run("fmt", "--check")
				}
				if out := run("set", "Sheet1!D2", "3"); !strings.Contains(out, "2 new unknowns") {
					t.Fatal(out)
				}
				if out := run("check"); !strings.Contains(out, "0 stored and vouched for, 3 missing") {
					t.Fatal(out)
				}
			})
		}
	}
}
