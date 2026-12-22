package xlsx

import (
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// editedBy makes one edit with the editor SHEETS_STREAM names and gives the file.
func editedBy(t *testing.T, data []byte, edit func(fixEditor) error) []byte {
	t.Helper()
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, os.WriteFile(path, data, 0o644))
	var e fixEditor
	var err error
	if os.Getenv("SHEETS_STREAM") == "never" {
		e, err = OpenEditorData(path, data)
	} else {
		e, err = OpenAuto(path, data)
	}
	must(t, err)
	defer e.Close()
	must(t, edit(e))
	out, err := e.Render()
	must(t, err)
	return out
}

func fixedBy(t *testing.T, data []byte) []byte {
	t.Helper()
	if res := checkData(t, "a.xlsx", data); res.Data != nil {
		return res.Data
	}
	return data
}

func awayFrom(e fixEditor) error { return e.Set("S", 33, 1, input.Parse("1", false)) }

// A formula typed in is computed over the whole array or range.
func TestTypedArrays(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "A2": "2", "A3": "3", "B1": "10", "B2": "20", "B3": "30"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error {
			for ref, f := range map[string]string{"D1": "=SUM(IFERROR(B1:B3,0))", "D20": "=SUM(IFERROR(B1:B3,0))",
				"D21": "=SUM(VLOOKUP({1;2;3},A1:B3,2,FALSE))", "D22": "=SUM(INDEX(B1:B3,{1;3}))"} {
				r, c, _ := grid.ParseCell(ref)
				if err := e.Set("S", r, c, input.Parse(f, false)); err != nil {
					return err
				}
			}
			return nil
		})
		wantResults(t, resultsOf(t, out), "D1=60 D20=60 D21=60 D22=40")
	})
}

// What reads a result kept though out of date is unknown too, however it reads it.
func TestReadersOfKept(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "A2": "6", "B2": "=[1]Rates!A2*A1|100", "B6": "=SUM([1]!Sales[Units])|42",
		"C1": "=B6+TODAY()*0|42", "C2": "=OFFSET(B1,5,0)*2|84", "C3": `=INDIRECT("B2")*2|200`, "C4": `=IFERROR(INDIRECT("B6"),0)|42`,
		"C5": "=SUMIF(A1:A2,6,B5)|42",
		"E1": "=[1]!Sales[Units]|10", "E2": "20", "F1": "=E2*2|40", "F2": "=IFERROR(E2,0)|20"}, ` fullCalcOnLoad="1"`)
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string {
		return strings.Replace(x, `<c r="E1"><f>`, `<c r="E1"><f t="array" ref="E1:E2">`, 1)
	})
	bothEditors(t, func(t *testing.T) {
		wantResults(t, resultsOf(t, fixedBy(t, data)), "B2=? B6=? C1=? C2=? C3=? C4=? C5=? E1=? F1=? F2=?")
		wantResults(t, resultsOf(t, editedBy(t, data, awayFrom)), "C1=? C2=? C3=? C4=? C5=? F1=? F2=?")
	})
}

// SUMIF adds the cells its short sum range stretches to.
func TestStretchedSumif(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "A2": "2", "A3": "1", "B1": "10", "B2": "20", "B3": "30", "D1": "=SUMIF(A1:A3,1,B1)|40"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error { return e.Set("S", 3, 2, input.Parse("100", false)) })
		wantResults(t, resultsOf(t, out), "D1=110")
	})
}

// An edit awayFrom keeps good results that read another workbook.
func TestLinkedSheetsAtOnce(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B1": "=SUM([1]Jan:Mar!A1)|100", "B2": "=B1+1|101", "B3": "=SUM([1]!Sales[Units])+SUM(S:Rates!A9)|42"}, "")
	bothEditors(t, func(t *testing.T) {
		wantResults(t, resultsOf(t, editedBy(t, data, awayFrom)), "B1=100 B2=101 B3=42")
	})
}

// The stamp leaves out a kept result whatever its sheet is called.
func TestStampSheetName(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B2": "=[1]Rates!A2*A1|100"}, ` fullCalcOnLoad="1"`)
	data = patchZip(t, data, "xl/workbook.xml", func(x string) string { return strings.Replace(x, `name="S"`, `name="İstanbul"`, 1) })
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error { return e.Set("Rates", 33, 1, input.Parse("1", false)) })
		wb, err := ReadBytes(out)
		must(t, err)
		if c := wb.Sheets[0].Get(2, 2); !c.Pending {
			t.Errorf("B2 vouched for: %+v", c)
		}
	})
}

// The stamp no longer matches once the values kept of a link change.
func TestStampLinks(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B3": "=[1]Rates!A1+1"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, awayFrom)
		out = patchZip(t, out, "xl/externalLinks/externalLink2.xml", func(x string) string { return strings.Replace(x, "<v>7</v>", "<v>70</v>", 1) })
		wb, err := ReadBytes(out)
		must(t, err)
		if c := wb.Sheet("S").Get(3, 2); !c.Pending {
			t.Errorf("B3 = %g vouched for, where the file now gives 71", c.Num)
		}
	})
}

// A stale result that reads another workbook stays, whatever else sheets cannot compute in it.
func TestStaleOtherReason(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "45000", "B1": `=TEXT(A1+[1]Rates!A2,"mmmm")|"March"`, "B2": `=_xlfn.REDUCE(0,[1]!Sales[Units],_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))|42`}, ` fullCalcOnLoad="1"`)
	bothEditors(t, func(t *testing.T) {
		wb, err := ReadBytes(fixedBy(t, data))
		must(t, err)
		for r := 1; r <= 2; r++ {
			if c := wb.Sheet("S").Get(r, 2); c.Kind == grid.Empty {
				t.Errorf("B%d lost its result", r)
			}
		}
	})
}

// setIn edits one cell of a sheet.
func setIn(sheet, ref, v string) func(e fixEditor) error {
	return func(e fixEditor) error {
		r, c, _ := grid.ParseCell(ref)
		return e.Set(sheet, r, c, input.Parse(v, false))
	}
}

// A range stretches however it is given, in every function that stretches one.
func TestStretchedRanges(t *testing.T) {
	cells := map[string]string{"A1": "1", "A2": "2", "A3": "1", "B1": "10", "B2": "20", "B3": "30", "B4": "=B3+1|31", "C1": "5", "C2": "6", "C3": "7",
		"D1": "=AVERAGEIF(A1:A3,1,B1)|20", "D2": "=SUMIF(A1:A3,1,B1:B2)|40", "D3": "=SUMIF(A1:A3,1,INDEX(B1:C1,1,1))|40", "D4": "=SUMIF(A1:A3,1,IF(A1=1,B1,C1))|40",
		"D5": "=SUMIF(A1:A3,1,First)|40", "D6": "=_xlfn.LET(_xlpm.r,A1:A3,_xlpm.s,B1,SUMIF(_xlpm.r,1,_xlpm.s))|40", "D7": "=LOOKUP(9,A1:A3,B1:B2)|30",
		"D8": "=LOOKUP(9,{1,2,3},B1:B2)|30", "D9": "=SUMIF(B1:C3,7,A1)|30", "D10": "=SUMIF(A2:A4,\"\",B2)|31", "D11": "=D1+1|21", "D12": "=IFERROR(SUMIF(A1:A3,1,Rates!A1),0)|1000",
		"D13": "=Total*2|80", "D14": "=LOOKUP(2,1/(A1:A3=1),B1:B2)|30"}
	data := linkedParts(t, cells, "")
	data = patchZip(t, data, "xl/workbook.xml", func(x string) string {
		return strings.Replace(x, "<definedNames>", `<definedNames><definedName name="First">S!$B$1</definedName><definedName name="Total">SUMIF(S!$A$1:$A$3,1,S!$B$1)</definedName>`, 1)
	})
	bothEditors(t, func(t *testing.T) {
		wantResults(t, resultsOf(t, editedBy(t, data, setIn("S", "B3", "100"))),
			"B4=101 D1=55 D2=110 D3=110 D4=110 D5=110 D6=110 D7=100 D8=100 D9=100 D10=101 D11=56 D12=1000 D13=220 D14=100")
		wantResults(t, resultsOf(t, editedBy(t, data, setIn("Rates", "A3", "5"))), "D12=1005 D1=20")
		wantResults(t, resultsOf(t, editedBy(t, data, setIn("S", "F1", "=SUMIF(A2:A4,\"\",B2)"))), "F1=31 D10=31")
	})
}

// A reference across sheets is followed on each of them, written either way.
func TestSheetsAtOnce(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B1": "=SUM('Jan 1:Rates'!A1)|1002", "B2": "=SUM(S:Rates!A9)|0", "B3": "=B1*2|2004", "B4": "=SUM(S:Rates!A1)+TODAY()*0|1002"}, "")
	data = patchZip(t, data, "xl/workbook.xml", func(x string) string { return strings.Replace(x, `name="S"`, `name="Jan 1"`, 1) })
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string { return strings.ReplaceAll(x, "S:Rates", "Jan 1:Rates") })
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string { return strings.ReplaceAll(x, "SUM(Jan 1:Rates!", "SUM('Jan 1:Rates'!") })
	at := func(data []byte) map[string]string {
		wb, err := ReadBytes(data)
		must(t, err)
		out := map[string]string{}
		for r := 1; r <= 3; r++ {
			c := wb.Sheet("Jan 1").Get(r, 2)
			out[grid.CellName(r, 2)] = "?"
			if !c.Pending {
				out[grid.CellName(r, 2)] = show(valueOnly(c))
			}
		}
		return out
	}
	bothEditors(t, func(t *testing.T) {
		wantResults(t, at(editedBy(t, data, setIn("Rates", "D30", "1"))), "B1=1002 B2=0 B3=2004")
		wantResults(t, at(editedBy(t, data, setIn("Rates", "A1", "1"))), "B1=? B2=0 B3=?")
		wantResults(t, at(editedBy(t, data, setIn("Jan 1", "A9", "1"))), "B1=1002 B2=? B3=2004")
	})
}

// What reads the cells of an array formula reads that formula.
func TestReadersOfArrays(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "A2": "3", "E1": "=A1:A2*2|5", "E2": "6", "F1": "=E2+1|7", "F2": "=SUM(E1:E2)|10", "I1": "=SUM(A1:A2)|5", "I2": "5", "J1": "=I2+1|6",
		"G1": "=[1]Rates!A1:A2*2|100", "G2": "200", "H1": "=G2+1|201", "H2": "=SUM(G1:G2)|300", "H3": `=IFERROR(INDIRECT("G2"),0)|200`}, ` fullCalcOnLoad="1"`)
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string {
		x = strings.Replace(x, `<c r="E1"><f>`, `<c r="E1"><f t="array" ref="E1:E2">`, 1)
		x = strings.Replace(x, `<c r="I1"><f>`, `<c r="I1"><f t="array" ref="I1:I2">`, 1)
		return strings.Replace(x, `<c r="G1"><f>`, `<c r="G1"><f t="array" ref="G1:G2">`, 1)
	})
	bothEditors(t, func(t *testing.T) {
		wantResults(t, resultsOf(t, fixedBy(t, data)), "E1=4 F1=7 F2=10 G1=? H1=? H2=? H3=?")
		wantResults(t, resultsOf(t, editedBy(t, data, setIn("S", "A2", "10"))), "E1=4 F1=21 F2=24 I1=12 J1=13 G1=? H1=? H2=? H3=?")
	})
}

// Nor does the stamp match once a table it reads by name changes.
func TestStampTables(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B3": "=SUM(Sales[Units])"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, awayFrom)
		wantResults(t, resultsOf(t, out), "B3=5")
		out = patchZip(t, out, "xl/tables/table1.xml", func(x string) string { return strings.Replace(x, `name="Units"`, `name="Price"`, 1) })
		wb, err := ReadBytes(out)
		must(t, err)
		if c := wb.Sheet("S").Get(3, 2); !c.Pending {
			t.Errorf("B3 = %g vouched for, though the table has no such column", c.Num)
		}
	})
}

// A file an earlier sheets saved is still vouched for, by what its stamp covers.
func TestEarlyStamp(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2", "B3": "=[1]Rates!A1+1"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, awayFrom)
		out = stampedEarly(t, out)
		wantResults(t, resultsOf(t, out), "B3=8")
		out = patchZip(t, out, "xl/worksheets/sheet2.xml", func(x string) string { return strings.Replace(x, "<v>5</v>", "<v>6</v>", 1) })
		wantResults(t, resultsOf(t, out), "B3=?")
	})
}

// stampedEarly gives a file sheets saved the stamp the first ones had.
func stampedEarly(t *testing.T, data []byte) []byte {
	t.Helper()
	o, err := openPackage(data)
	must(t, err)
	names, err := o.p.valueParts(true)
	must(t, err)
	early := fingerprint(names, func(n string) []byte { b, _ := o.p.read(n); return b })
	return patchZip(t, data, "docProps/custom.xml", func(x string) string {
		return regexp.MustCompile(stampNow+"[0-9a-f]{64}").ReplaceAllString(x, "v1 "+early)
	})
}

// What the sheets of the first stamps stored for a SUBTOTAL over hidden rows
// is not vouched for: it is computed again, alone or through a name.
func TestEarlyStampHiddenRows(t *testing.T) {
	data, err := os.ReadFile("testdata/meant.xlsx")
	must(t, err)
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error { return e.Set("Low", 3, 1, input.Parse("20", false)) })
		wrong := patchZip(t, out, "xl/worksheets/sheet2.xml", func(x string) string {
			if !strings.Contains(x, "<v>80</v>") || !strings.Contains(x, "<v>161</v>") {
				t.Fatalf("not the results to spoil: %s", x)
			}
			return strings.Replace(strings.Replace(x, "<v>80</v>", "<v>100</v>", 1), "<v>161</v>", "<v>201</v>", 1)
		})
		early := stampedEarly(t, wrong)
		wb, err := ReadBytes(early)
		must(t, err)
		s := wb.Sheet("Low")
		for r, want := range map[int]float64{1: 80, 2: 161} {
			if got := wb.Value(s, r, 3); got.Num != want || got.Pending {
				t.Errorf("C%d reads %v (pending %v), want %v", r, got.Num, got.Pending, want)
			}
		}
		out = editedBy(t, early, func(e fixEditor) error { return e.Set("Prices", 9, 9, input.Parse("1", false)) })
		part, err := readPart(out, "Low")
		must(t, err)
		b := string(part)
		if !strings.Contains(b, "<v>80</v>") || !strings.Contains(b, "<v>161</v>") {
			t.Errorf("an edit elsewhere keeps the early results: %s", b)
		}
	})
}
