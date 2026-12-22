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
		if name == "" || len(only) > 0 && !strings.Contains(" "+strings.Join(only, " ")+" ", " "+name+" ") {
			continue
		}
		var lines strings.Builder
		for i, l := range script {
			fmt.Fprintf(&lines, "try\n%s\non error m\nset res to res & \"refused %d: \" & m & linefeed\nend try\n", l, i+1)
		}
		saved, res, err := d.Edit("follow-"+name+".xlsx", before, lines.String(), "")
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
