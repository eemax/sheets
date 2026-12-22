package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const followDir = "internal/xlsx/testdata/follow"

// recordFollow asks desktop Excel where everything that names a cell goes
// when cells move: a workbook with one of each (followBook) is opened and
// saved by Excel, then edited afresh for each scenario of cases.txt, and what
// then names cells is written down (excel.Places).
func recordFollow(args []string) error {
	fs := flag.NewFlagSet("record-follow", flag.ExitOnError)
	raw := fs.String("raw", filepath.Join(rawDir(), "follow"), "folder for the workbooks as Excel saved them")
	keep := fs.Bool("keep-before", false, "use the before.xlsx recorded, for one more scenario")
	only := parse(fs, args)
	b, err := os.ReadFile(filepath.Join(followDir, "cases.txt"))
	if err != nil {
		return err
	}
	if err := os.MkdirAll(*raw, 0o755); err != nil {
		return err
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	before, err := os.ReadFile(filepath.Join(followDir, "before.xlsx"))
	if !*keep || err != nil {
		made, err := followBook()
		if err != nil {
			return err
		}
		os.WriteFile(filepath.Join(*raw, "made.xlsx"), made, 0o644)
		// Excel's own file from here on: what it saved, less who saved it.
		if before, _, err = d.Edit("follow.xlsx", made, "", ""); err != nil {
			return err
		}
		if before, err = excel.Anonymous(before); err != nil {
			return err
		}
		if err := os.WriteFile(filepath.Join(followDir, "before.xlsx"), before, 0o644); err != nil {
			return err
		}
	}
	more, err := os.ReadFile(filepath.Join(followDir, "more.xlsx"))
	if !*keep || err != nil {
		made, err := moreBook(before)
		if err != nil {
			return err
		}
		os.WriteFile(filepath.Join(*raw, "more-made.xlsx"), made, 0o644)
		if more, _, err = d.Edit("follow-more.xlsx", made,
			`consolidate (range "R20" of worksheet "Data" of wb) sources {"Other!R1C1:R3C3"} consolidation function do sum`+"\n", ""); err != nil {
			return err
		}
		if more, err = excel.Anonymous(more); err != nil {
			return err
		}
		if err := os.WriteFile(filepath.Join(followDir, "more.xlsx"), more, 0o644); err != nil {
			return err
		}
	}
	var failed error
	for _, block := range strings.Split(string(b), "\n\n") {
		var name string
		var script []string
		for _, l := range strings.Split(block, "\n") {
			if n, ok := strings.CutPrefix(l, "case: "); ok {
				name = n
			}
			if s, ok := strings.CutPrefix(l, "excel: "); ok {
				script = append(script, s)
			}
		}
		start := before
		if strings.HasPrefix(name, "more-") {
			start = more
		}
		if name == "" || len(only) > 0 && !strings.Contains(" "+strings.Join(only, " ")+" ", " "+name+" ") {
			continue
		}
		var lines strings.Builder
		for i, l := range script {
			fmt.Fprintf(&lines, "try\n%s\non error m\nset res to res & \"refused %d: \" & m & linefeed\nend try\n", l, i+1)
		}
		saved, res, err := d.Edit("follow-"+name+".xlsx", start, lines.String(), "")
		if err != nil {
			failed = errors.Join(failed, fmt.Errorf("%s: %w", name, err))
			if errors.Is(err, excel.ErrBlocked) {
				return failed
			}
			continue
		}
		os.WriteFile(filepath.Join(*raw, name+".xlsx"), saved, 0o644)
		places, err := excel.Places(saved)
		if err != nil {
			return err
		}
		body := fmt.Sprintf("desktop\t%s\nasked\t%x\n", d.Source, sha256.Sum256([]byte(strings.Join(script, "\n"))))
		if res = strings.TrimSpace(res); res != "" {
			body += res + "\n"
		}
		body += "after\n" + strings.Join(places, "\n") + "\n"
		text := fmt.Sprintf("# Recorded by scripts/oracle.sh record-follow. Never edit it by hand.\nsum\t%x\n%s", sha256.Sum256([]byte(body)), body)
		if err := os.WriteFile(filepath.Join(followDir, name+".txt"), []byte(text), 0o644); err != nil {
			return err
		}
		fmt.Printf("%s: %d places %s\n", name, len(places), res)
	}
	return failed
}

// followBook is a workbook with one of each thing that names a cell, as far
// as Excel for Mac takes them.
func followBook() ([]byte, error) {
	f := excelize.NewFile()
	defer f.Close()
	var errs []error
	try := func(err error) { errs = append(errs, err) }
	try(f.SetSheetName("Sheet1", "Data"))
	for _, s := range []string{"Other", "Fil", "P", "Led", "Tab"} {
		_, err := f.NewSheet(s)
		try(err)
	}
	rows := func(sheet string) {
		for r := 1; r <= 10; r++ {
			row := []any{fmt.Sprintf("r%d", r%3), r, r * 10, r * 100}
			if r == 1 {
				row = []any{"K", "Region", "W", "X"}
			}
			try(f.SetSheetRow(sheet, fmt.Sprintf("A%d", r), &row))
		}
	}
	rows("Data")
	rows("Fil")
	rows("Tab")
	try(f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"F3", "F5"}, Range: []string{"Data!B3:D3", "Data!B5:D5"}}))
	try(f.AddSparkline("Other", &excelize.SparklineOptions{Location: []string{"B2"}, Range: []string{"Data!C2:C10"}}))
	shape := func(sheet, cell, name, pos string, h uint) {
		try(f.AddShape(sheet, &excelize.Shape{Cell: cell, Type: "rect", Width: 130, Height: h, Format: excelize.GraphicOptions{Positioning: pos, Name: name}, Paragraph: []excelize.RichTextRun{{Text: name}}}))
	}
	shape("Data", "H2", "Linked", "twoCell", 110)
	shape("Data", "H12", "OneCell", "oneCell", 70)
	shape("Data", "H18", "Fixed", "absolute", 70)
	shape("Data", "L5", "InRow", "twoCell", 10)
	shape("Data", "L2", "Tall", "twoCell", 150)
	shape("Other", "D2", "LinkedAway", "twoCell", 60)
	try(f.AddFormControl("Data", excelize.FormControl{Cell: "N2", Type: excelize.FormControlCheckBox, Text: "ok", CellLink: "$C$5"}))
	try(f.AddFormControl("Other", excelize.FormControl{Cell: "D8", Type: excelize.FormControlSpinButton, CurrentVal: 3, MinVal: 1, MaxVal: 9, IncChange: 1, CellLink: "$C$5"}))
	try(f.AddChart("Data", "H25", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{
		{Name: "Data!$C$1", Categories: "Data!$A$2:$A$10", Values: "Data!$C$2:$C$10"}}}))
	try(f.AutoFilter("Fil", "A1:D10", []excelize.AutoFilterOptions{{Column: "B", Expression: "x == 3"}}))
	for _, r := range []int{2, 4, 5, 6, 7, 8, 9, 10} {
		try(f.SetRowVisible("Fil", r, false))
	}
	try(f.InsertPageBreak("Data", "C6"))
	try(f.SetCellFormula("Data", "G5", "SUM(B5:D5)"))
	try(f.SetCellHyperLink("Other", "A1", "Data!C5", "Location"))
	try(f.SetDefinedName(&excelize.DefinedName{Name: "Nc", RefersTo: "Data!$C$5"}))
	try(f.SetDefinedName(&excelize.DefinedName{Name: "Rate", RefersTo: "Data!$C$3"}))
	try(f.SetDefinedName(&excelize.DefinedName{Name: "Calc", RefersTo: "_xlfn.LET(_xlpm.x,2,_xlpm.x*Rate)"}))
	try(f.SetCellFormula("Other", "A3", "Calc"))
	try(f.AddPivotTable(&excelize.PivotTableOptions{DataRange: "Data!A1:D10", PivotTableRange: "P!B4:C12",
		Rows: []excelize.PivotTableField{{Data: "K"}}, Data: []excelize.PivotTableField{{Data: "W", Subtotal: "Sum"}}}))
	for i, row := range [][]any{{"What", "Amt", "Bal"}, {"a", 10}, {"b", 20}, {"c", 30}, {"d", 40}} {
		row := row
		try(f.SetSheetRow("Led", fmt.Sprintf("A%d", 3+i), &row))
		if i > 0 {
			try(f.SetCellFormula("Led", fmt.Sprintf("C%d", 3+i), fmt.Sprintf("N(C%d)+B%d", 2+i, 3+i)))
		}
	}
	try(f.AddTable("Led", &excelize.Table{Range: "A3:C7", Name: "Ledger"}))
	try(f.AddTable("Tab", &excelize.Table{Range: "A1:D10", Name: "Tb"}))
	try(f.AddSlicer("Tab", &excelize.SlicerOptions{Name: "Region", Cell: "G2", TableSheet: "Tab", TableName: "Tb", Caption: "Region"}))
	if err := errors.Join(errs...); err != nil {
		return nil, err
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		return nil, err
	}
	return inject(buf.Bytes(), func(name string, b []byte) []byte {
		s := string(b)
		switch {
		case name == "xl/worksheets/sheet1.xml":
			s = strings.Replace(s, "</sheetData>", `</sheetData><protectedRanges><protectedRange sqref="B7:B8" name="In"/></protectedRanges>`+
				`<scenarios current="0"><scenario name="Low" count="1" user="u"><inputCells r="B5" val="1"/></scenario></scenarios>`, 1)
			s = regexp.MustCompile(`(</(?:rowBreaks|colBreaks)>)(<(?:legacy|drawing))`).ReplaceAllString(s,
				`$1<cellWatches><cellWatch r="C5"/></cellWatches><ignoredErrors><ignoredError sqref="C4:D5" numberStoredAsText="1"/></ignoredErrors>$2`)
		case strings.HasPrefix(name, "xl/drawings/drawing") && strings.Contains(s, "Linked"):
			link := "$C$5"
			if strings.Contains(s, "LinkedAway") {
				link = "Data!$C$5"
			}
			i := strings.Index(s, "<xdr:sp ")
			s = s[:i] + regexp.MustCompile(`textlink="[^"]*"`).ReplaceAllLiteralString(s[i:i+strings.Index(s[i:], ">")], `textlink="`+link+`"`) + s[i+strings.Index(s[i:], ">"):]
		case strings.HasSuffix(name, ".vml") && strings.Contains(s, "Spin"):
			s = strings.Replace(s, "$C$5", "Data!$C$5", 1)
		case strings.HasPrefix(name, "xl/tables/") && strings.Contains(s, `"Ledger"`):
			s = regexp.MustCompile(`(<tableColumn id="3" name="Bal")\s*(?:/>|></tableColumn>)`).ReplaceAllString(s, `$1><calculatedColumnFormula>N(C3)+B4</calculatedColumnFormula></tableColumn>`)
		}
		return []byte(s)
	})
}

// moreBook adds to before.xlsx what excelize does not make: rules that read
// other cells and sheets, a what-if data table, sorts. (Excel adds a
// consolidation.) (The
// table is where TestFollowPlaces tries every place.)
func moreBook(before []byte) ([]byte, error) {
	const (
		x14  = `xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"`
		more = `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ` + x14 + `><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Other!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>K9</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`
	)
	var bad error
	put := func(s *string, before, text string) {
		if strings.Count(*s, before) != 1 {
			bad = errors.Join(bad, fmt.Errorf("%d of %s", strings.Count(*s, before), before))
		}
		*s = strings.Replace(*s, before, text+before, 1)
	}
	edits := map[string]func(s *string){
		"xl/worksheets/sheet1.xml": func(s *string) {
			put(s, "</sheetData>", `<row r="13"><c r="L13"><f t="dataTable" ref="L13:M14" dt2D="1" dtr="1" r1="B5" r2="C5"/><v>1</v></c><c r="M13"><v>1</v></c></row><row r="14"><c r="L14"><v>1</v></c><c r="M14"><v>1</v></c></row>`)
			put(s, "<pageMargins", `<mergeCells count="1"><mergeCell ref="K6:L7"/></mergeCells>`+
				`<conditionalFormatting sqref="C6:C9"><cfRule type="expression" priority="1"><formula>C6&gt;$B$7</formula></cfRule></conditionalFormatting>`+
				`<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="D6:D9"><formula1>$A$6:$A$9</formula1></dataValidation></dataValidations>`+
				`<hyperlinks><hyperlink ref="B6" location="Other!A1" display="9"/></hyperlinks>`)
			put(s, "</extLst>", more)
		},
		"xl/worksheets/sheet2.xml": func(s *string) {
			put(s, "<hyperlinks>", `<conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="1"><formula>A1&gt;Data!$C$5</formula></cfRule></conditionalFormatting>`+
				`<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="A2:A3"><formula1>Data!$A$6:$A$9</formula1></dataValidation></dataValidations>`)
			put(s, "</extLst>", strings.ReplaceAll(strings.ReplaceAll(more, "Other!$A$1:$A$3", "Data!$B$6:$B$9"), "K9", "K2:K3"))
		},
		"xl/worksheets/sheet3.xml": func(s *string) {
			put(s, "</autoFilter>", `<sortState ref="A2:D10"><sortCondition ref="C2:C10"/></sortState>`)
		},
		"xl/worksheets/sheet6.xml": func(s *string) {
			put(s, "<pageMargins", `<conditionalFormatting sqref="L3:L6"><cfRule type="expression" priority="1"><formula>L3&gt;$M$3</formula></cfRule></conditionalFormatting>`+
				`<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="M4:M5"><formula1>$L$3:$L$6</formula1></dataValidation></dataValidations>`)
			put(s, "<drawing", `<ignoredErrors><ignoredError sqref="L3:M4" numberStoredAsText="1"/></ignoredErrors>`)
			put(s, "</extLst>", `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" `+x14+`><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Tab!L3:M3</xm:f><xm:sqref>N3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>`)
		},
		"xl/tables/table2.xml": func(s *string) {
			put(s, "<tableColumns", `<sortState ref="A2:D10"><sortCondition ref="C2:C10"/></sortState>`)
		},
	}
	out, err := inject(before, func(name string, b []byte) []byte {
		if fn := edits[name]; fn != nil {
			s := string(b)
			fn(&s)
			return []byte(s)
		}
		return b
	})
	return out, errors.Join(err, bad)
}

// inject passes the parts of a package through fn.
func inject(data []byte, fn func(name string, b []byte) []byte) ([]byte, error) {
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, f := range z.File {
		r, err := f.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		p, err := w.Create(f.Name)
		if err != nil {
			return nil, err
		}
		p.Write(fn(f.Name, b))
	}
	err = w.Close()
	return out.Bytes(), err
}
