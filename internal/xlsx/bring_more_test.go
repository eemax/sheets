package xlsx

import (
	"fmt"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// made is a workbook with the sheets Src and Rates, as fill makes them.
func made(t testing.TB, d1904 bool, fill func(f *excelize.File)) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &d1904}); err != nil {
		t.Fatal(err)
	}
	f.SetSheetName("Sheet1", "Src")
	f.NewSheet("Rates")
	fill(f)
	b, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	return b.Bytes()
}

func lastSheet(t testing.TB, data []byte) string {
	t.Helper()
	wb, err := ReadBytes(data)
	if err != nil {
		t.Fatal(err)
	}
	return partsLike(t, data, fmt.Sprintf(`^xl/worksheets/sheet%d\.xml$`, len(wb.Sheets)))
}

// TestBringNamesInRules: what a name stands for is one value in the formula that
// has it in its stead, and a name that counts from where it is used has none.
func TestBringNamesInRules(t *testing.T) {
	src := made(t, false, func(f *excelize.File) {
		f.SetCellValue("Rates", "A1", .1)
		f.SetCellValue("Rates", "A2", .2)
		f.SetCellValue("Rates", "A3", -3)
		for name, text := range map[string]string{"Tax": "Rates!$A$1+Rates!$A$2", "One": "Rates!$A$1", "Again": "Tax", "Low": "-Rates!$A$2",
			"Beside": "Src!B1+Rates!$A$1", "Pick": "Rates!$A$1:$A$2"} {
			if err := f.SetDefinedName(&excelize.DefinedName{Name: name, RefersTo: text}); err != nil {
				t.Fatal(err)
			}
		}
		for i, rule := range []string{"$A1>Tax*5", "$A1>One*5", "$A1>Again*5", "$A1>Low^2", "$A1>Tax", "$A1>2^Rates!$A$3", "$A1>Beside"} {
			at := fmt.Sprintf("%c1:%[1]c9", 'A'+i)
			style, _ := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
			if err := f.SetConditionalFormat("Src", at, []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: rule, Format: &style}}); err != nil {
				t.Fatal(err)
			}
		}
		v := excelize.NewDataValidation(true)
		v.SetSqref("B1")
		v.Type, v.Formula1 = "custom", "B1&lt;10/Tax"
		f.AddDataValidation("Src", v)
		l := excelize.NewDataValidation(true)
		l.SetSqref("C1")
		l.Type, l.Formula1 = "list", "Pick"
		f.AddDataValidation("Src", l)
	})
	data, _, notes, err := brought(t, fixtureBook(t, "museum.xlsx"), Other{Name: "s.xlsx", Data: src}, "Src", "")
	if err != nil {
		t.Fatal(err)
	}
	sheet := lastSheet(t, data)
	for _, want := range []string{"$A1>(0.1+0.2)*5<", "$A1>0.1*5<", "$A1>(-0.2)^2<", "$A1>(0.1+0.2)<", "$A1>2^-3<", "B1<10/(0.1+0.2)<"} {
		if !strings.Contains(sheet, want) {
			t.Errorf("no %s", want)
		}
	}
	if n := strings.Count(sheet, "$A1>(0.1+0.2)*5<"); n != 2 {
		t.Errorf("%d rules by Tax or a name for it, not 2", n)
	}
	said := strings.Join(notes, "\n")
	if strings.Contains(sheet, "B1+0.1") || !strings.Contains(said, "it is left out (G1:G9)") {
		t.Errorf("the rule by a name that counts from its cell:\n%s", said)
	}
}

// TestBringDaysInRules: a day is a day in a scale, bars, icons and validations too,
// and is moved once; where a number may be one, the sheet is refused.
func TestBringDaysInRules(t *testing.T) {
	for _, from1904 := range []bool{false, true} {
		day, there := 46023, 46023-1462 // 2026-01-01
		if from1904 {
			day, there = there, day
		}
		into := made(t, !from1904, func(*excelize.File) {})
		book := func(more func(f *excelize.File)) []byte {
			return made(t, from1904, func(f *excelize.File) {
				date, _ := f.NewStyle(&excelize.Style{NumFmt: 14})
				for r := 1; r <= 5; r++ {
					for _, col := range []string{"A", "C"} {
						f.SetCellValue("Src", fmt.Sprint(col, r), day+r)
						f.SetCellStyle("Src", fmt.Sprint(col, r), fmt.Sprint(col, r), date)
					}
					f.SetCellValue("Src", fmt.Sprint("B", r), 100*r)
				}
				f.SetCellValue("Rates", "A1", day)
				f.SetCellStyle("Rates", "A1", "A1", date)
				more(f)
			})
		}
		format := func(f *excelize.File, at string, o excelize.ConditionalFormatOptions) {
			style, _ := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
			if o.Type == "cell" || o.Type == "formula" {
				o.Format = &style
			}
			if err := f.SetConditionalFormat("Src", at, []excelize.ConditionalFormatOptions{o}); err != nil {
				t.Fatal(err)
			}
		}
		valid := func(f *excelize.File, at, typ, text string) {
			v := excelize.NewDataValidation(true)
			v.SetSqref(at)
			v.Type, v.Formula1, v.Operator = typ, text, "greaterThan"
			if err := f.AddDataValidation("Src", v); err != nil {
				t.Fatal(err)
			}
		}
		num, now := fmt.Sprint(day), fmt.Sprint(there)
		scale := func(v string) excelize.ConditionalFormatOptions {
			return excelize.ConditionalFormatOptions{Type: "2_color_scale", Criteria: "=", MinType: "num", MaxType: "percent", MinValue: v, MaxValue: "90", MinColor: "#FF0000", MaxColor: "#00FF00"}
		}
		data, _, notes, err := brought(t, into, Other{Name: "s.xlsx", Data: book(func(f *excelize.File) {
			format(f, "A1:A5", scale(num))
			format(f, "B1:B5", scale("50000")) // an amount
			format(f, "C1:C5", excelize.ConditionalFormatOptions{Type: "cell", Criteria: ">", Value: "Rates!$A$1"})
			format(f, "A1:A4", excelize.ConditionalFormatOptions{Type: "cell", Criteria: ">", Value: num})
			format(f, "C1:C4", excelize.ConditionalFormatOptions{Type: "formula", Criteria: "$C1>Rates!$A$1"})
			valid(f, "D1", "date", num)
			valid(f, "D2", "date", "Rates!$A$1")
			valid(f, "B1", "decimal", "50000")
			valid(f, "A1", "whole", num)
		})}, "Src", "Copy")
		if err != nil {
			t.Fatal(err)
		}
		sheet := lastSheet(t, data)
		if strings.Contains(sheet, `"`+num+`"`) || strings.Contains(sheet, ">"+num+"<") {
			t.Errorf("a day is still %s: %s", num, sheet)
		}
		for want, n := range map[string]int{`val="` + now + `"`: 1, ">" + now + "</formula>": 3, "$C1>" + now + "<": 1, ">" + now + "</formula1>": 3, `val="50000"`: 1, ">50000<": 1, `val="90"`: 2} {
			if got := strings.Count(sheet, want); got != n {
				t.Errorf("%s stands there %d times, not %d", want, got, n)
			}
		}
		if t.Failed() {
			t.Log(notes, "\n", sheet)
		}
		for what, more := range map[string]func(f *excelize.File){
			"a custom validation": func(f *excelize.File) { valid(f, "A1:A5", "custom", "A1>"+num) },
			"by a name": func(f *excelize.File) {
				f.SetDefinedName(&excelize.DefinedName{Name: "Cut", RefersTo: num})
				valid(f, "A1:A5", "custom", "A1>Cut")
			},
			"a scale over days and amounts": func(f *excelize.File) { format(f, "A1:B5", scale(num)) },
			"a rule by a formula":           func(f *excelize.File) { format(f, "A1:A5", excelize.ConditionalFormatOptions{Type: "formula", Criteria: "$A1>" + num}) },
			"a scale over nothing yet":      func(f *excelize.File) { format(f, "H1:H5", scale(num)) },
		} {
			if _, _, _, err := brought(t, into, Other{Name: "s.xlsx", Data: book(more)}, "Src", "Copy"); err == nil || !strings.Contains(err.Error(), "may have a day written as a number") {
				t.Errorf("%s: %v", what, err)
			}
		}
	}
}

// TestBringSaid: what reads places by a text, tells of its workbook, or holds a
// picture is not the same here, and that is said.
func TestBringSaid(t *testing.T) {
	src := made(t, false, func(f *excelize.File) {
		f.SetCellValue("Rates", "A1", 2)
		f.SetDefinedName(&excelize.DefinedName{Name: "Place", RefersTo: "Src!$B$2"})
		f.SetDefinedName(&excelize.DefinedName{Name: "Mine", RefersTo: "SHEET()"})
		for cell, v := range map[string]string{"B1": "Rates", "B2": "Rates!A1", "B3": "A1", "B4": "Rat", "E1": "#VALUE!"} {
			f.SetCellValue("Src", cell, v)
		}
		for cell, text := range map[string]string{
			"C1": `INDIRECT(ADDRESS(1,1,1,1,B1))`, "C2": `INDIRECT(Place)`, "C3": `INDIRECT(B4&"es"&CHAR(33)&"A1")`, "C4": `INDIRECT(OFFSET(B1,1,0))`, "C5": `INDIRECT(C9)`, "C9": `B4&"es!A1"`,
			"D1": `INDIRECT(ADDRESS(3,2))`, "D2": `INDIRECT(B3)`, "D3": `INDIRECT("B"&3)`,
			"F1": `SHEET()`, "F2": `SHEETS()`, "F3": `Mine`, "F4": `F1+1`,
		} {
			f.SetCellFormula("Src", cell, text)
		}
	})
	p, err := openParts(src)
	if err != nil {
		t.Fatal(err)
	}
	const head = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
	p.put("xl/metadata.xml", []byte(head+`<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="r"><metadataTypes count="1"><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="3"><bk><extLst><ext uri="u"><xlrd:rvb i="0"/></ext></extLst></bk><bk><extLst><ext uri="u"><xlrd:rvb i="1"/></ext></extLst></bk><bk><extLst><ext uri="u"><xlrd:rvb i="2"/></ext></extLst></bk></futureMetadata><valueMetadata count="3"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk><bk><rc t="1" v="2"/></bk></valueMetadata></metadata>`))
	p.put("xl/richData/rdrichvalue.xml", []byte(head+`<rvData xmlns="r"><rv s="0"><v>0</v></rv><rv s="1"><v>0</v></rv><rv s="2"><v>0</v></rv></rvData>`))
	p.put("xl/richData/rdrichvaluestructure.xml", []byte(head+`<rvStructures xmlns="r"><s t="_localImage"/><s t="_error"/><s t="_linkedentity2"/></rvStructures>`))
	sheet := partsLike(t, src, `^xl/worksheets/sheet1\.xml$`)
	raw, _ := p.p.read("xl/worksheets/sheet1.xml")
	sheet = string(raw)
	for i, row := range []string{"1", "2", "3"} {
		at := strings.Index(sheet, `<row r="`+row+`"`)
		end := at + strings.Index(sheet[at:], "</row>")
		sheet = sheet[:end] + fmt.Sprintf(`<c r="H%s" t="e" vm="%d"><v>#VALUE!</v></c>`, row, i+1) + sheet[end:]
	}
	p.put("xl/worksheets/sheet1.xml", []byte(sheet))
	if src, err = p.file(); err != nil {
		t.Fatal(err)
	}
	into := made(t, false, func(f *excelize.File) { f.SetCellValue("Rates", "A1", 999) })
	data, e, notes, err := brought(t, into, Other{Name: "s.xlsx", Data: src}, "Src", "Copy")
	if err != nil {
		t.Fatal(err)
	}
	said := strings.Join(notes, "\n")
	for _, want := range []string{"5 formulas read places named in a text (INDIRECT), which did not come", "1 picture placed in a cell on Src is not brought: #VALUE! stands there (H1)", "1 linked data type on Src is not brought: #VALUE! stands there (H3)"} {
		if !strings.Contains(said, want) {
			t.Errorf("not said: %s", want)
		}
	}
	wb, err := ReadBytes(data)
	if err != nil {
		t.Fatal(err)
	}
	s := wb.Sheet("Copy")
	for r := 1; r <= 5; r++ {
		if c := s.At(r, 3); c == nil || c.Formula != "" || c.Num == 999 {
			t.Errorf("C%d is %+v", r, c)
		}
	}
	for r := 1; r <= 3; r++ {
		if c := s.At(r, 4); c == nil || c.Formula == "" {
			t.Errorf("D%d, which reads the sheet itself, is no formula", r)
		}
	}
	for r := 1; r <= 4; r++ {
		if c := wb.Value(s, r, 6); !c.Pending {
			t.Errorf("F%d is %+v, and not unknown", r, c)
		}
	}
	if t.Failed() {
		t.Log(said, "\n", e.Warnings())
	}
}
