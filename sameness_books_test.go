package sheets_test

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"io/fs"
	"math/rand"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"sync"
	"testing"

	"github.com/eemax/sheets"
	"github.com/xuri/excelize/v2"
)

// What TestSameness starts from: every test workbook of the repo that opens, and
// workbooks made here, with excelize and by hand in their XML, never with sheets'
// own editors.

type startBook struct {
	name string // base name, what the workbook is called
	from string // the file, or what made it
	data []byte
}

// startBooks are the repo's test workbooks a program could hold. House_excel and its
// like, with a sheet for every kind of thing, cost seconds a change: the size keeps them out.
var startBooks = sync.OnceValues(func() ([]startBook, error) {
	var out []startBook
	for _, root := range []string{"internal", "cmd"} {
		err := filepath.WalkDir(root, func(file string, d fs.DirEntry, err error) error {
			if err == nil && d.IsDir() && d.Name() == "refuse" {
				return filepath.SkipDir // files at fault, for the fuzzer to refuse
			}
			if err != nil || d.IsDir() || filepath.Ext(file) != ".xlsx" {
				return err
			}
			data, err := os.ReadFile(file)
			if err != nil {
				return err
			}
			if len(data) > 60<<10 {
				return nil
			}
			w, err := sheets.Open(d.Name(), data)
			if err != nil || changesByItself(w) {
				return nil
			}
			out = append(out, startBook{d.Name(), file, data})
			return nil
		})
		if err != nil {
			return nil, err
		}
	}
	if len(out) < 100 {
		return nil, fmt.Errorf("%d test workbooks found", len(out))
	}
	return out, nil
})

var byItself = regexp.MustCompile(`(?i)\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY)\(`)

// changesByItself tells whether a workbook gives other values each time it is computed.
func changesByItself(w *sheets.Workbook) bool {
	for _, sheet := range w.Sheets() {
		for _, c := range w.Cells(w.Used(sheet)) {
			if c.Formula != "" && byItself.MatchString(c.Formula) {
				return true
			}
		}
	}
	return false
}

// aStart picks what a run starts from; only, when not "", names it.
func aStart(t testing.TB, r *rand.Rand, only string) startBook {
	some, err := startBooks()
	if err != nil {
		t.Fatal(err)
	}
	made, n, seed := r.Intn(100) < 45, r.Intn(len(some)), r.Int63()
	switch {
	case only == "made":
		made = true
	case only != "":
		for _, b := range some {
			if b.name == only || strings.HasSuffix(b.from, only) {
				return b
			}
		}
		t.Fatalf("no test workbook is called %s", only)
	}
	if !made {
		return some[n]
	}
	data, err := madeBook(rand.New(rand.NewSource(seed)))
	if err != nil {
		t.Fatalf("made %d: %v", seed, err)
	}
	return startBook{"made.xlsx", fmt.Sprintf("madeBook(%d)", seed), data}
}

// madeBook is a workbook with records on its sheets and some of all a sheet can have.
func madeBook(r *rand.Rand) ([]byte, error) {
	f := excelize.NewFile()
	defer f.Close()
	var failed error
	must := func(err error) {
		if err != nil && failed == nil {
			failed = err
		}
	}
	chance := func(percent int) bool { return r.Intn(100) < percent }
	at := func(col, row int) string { s, _ := excelize.CoordinatesToCellName(col, row); return s }
	style := func(s excelize.Style) int { n, err := f.NewStyle(&s); must(err); return n }
	yellow := style(excelize.Style{Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FFF2CC"}}})
	bold := style(excelize.Style{Font: &excelize.Font{Bold: true, Color: "1F4E78"}, Border: []excelize.Border{{Type: "bottom", Color: "808080", Style: 1}}})
	money := style(excelize.Style{NumFmt: 4})
	date := style(excelize.Style{CustomNumFmt: ptr("yyyy-mm-dd")})
	percent := style(excelize.Style{NumFmt: 10, Alignment: &excelize.Alignment{Horizontal: "center", WrapText: true}})

	names := []string{"Data"}
	for _, n := range []string{"Net prices", "Sum", "Översikt"} {
		if chance(50) {
			_, err := f.NewSheet(n)
			must(err)
			names = append(names, n)
		}
	}
	must(f.SetSheetName("Sheet1", "Data"))
	quoted := func(s string) string { return "'" + s + "'" }
	totals := map[string]int{} // tables by name, with a total row: how many rows down
	calculated := map[string]string{}
	for i, s := range names {
		rows := []int{5, 9, 14, 30, 60}[r.Intn(5)]
		if chance(6) {
			rows = 150 + r.Intn(250)
		}
		top := 1
		if chance(20) {
			top = 3 // a title above
			must(f.SetCellValue(s, "A1", "Report of "+s))
			if chance(60) {
				must(f.MergeCell(s, "A1", "D1"))
				must(f.SetCellStyle(s, "A1", "D1", bold))
			}
		}
		last := top + rows
		for c, h := range []string{"Name", "Region", "Units", "Price", "Net", "Date", "Note"} {
			must(f.SetCellValue(s, at(c+1, top), h))
		}
		table := chance(35)
		shared := chance(40) && !table
		for row := top + 1; row <= last; row++ {
			must(f.SetCellValue(s, at(1, row), fmt.Sprintf("%s %d", []string{"cup", "jug", "Bowl", "R&D <x>", " pan"}[r.Intn(5)], row)))
			if !chance(8) {
				must(f.SetCellValue(s, at(2, row), []string{"North", "South", "East"}[r.Intn(3)]))
			}
			must(f.SetCellValue(s, at(3, row), r.Intn(50)))
			must(f.SetCellValue(s, at(4, row), float64(r.Intn(4000))/8))
			switch {
			case table:
				must(f.SetCellFormula(s, at(5, row), fmt.Sprintf("C%d*D%d", row, row)))
			case shared && row == top+1:
				ref, kind := at(5, row)+":"+at(5, last), excelize.STCellFormulaTypeShared
				must(f.SetCellFormula(s, at(5, row), fmt.Sprintf("C%d*D%d", row, row), excelize.FormulaOpts{Ref: &ref, Type: &kind}))
			case !shared && chance(90):
				must(f.SetCellFormula(s, at(5, row), fmt.Sprintf([]string{"C%[1]d*D%[1]d", "IF(C%[1]d>9,D%[1]d,\"-\")", "SUM(C%[1]d:D%[1]d)"}[r.Intn(3)], row)))
			}
			if chance(70) {
				must(f.SetCellValue(s, at(6, row), 46000+r.Intn(400)))
				must(f.SetCellStyle(s, at(6, row), at(6, row), date))
			}
			switch r.Intn(12) {
			case 0:
				must(f.SetCellRichText(s, at(7, row), []excelize.RichTextRun{{Text: "half "}, {Text: "bold", Font: &excelize.Font{Bold: true}}}))
			case 1:
				must(f.SetCellValue(s, at(7, row), chance(50)))
			case 2:
				must(f.SetCellValue(s, at(7, row), "two\nlines"))
			case 3:
				if i > 0 {
					must(f.SetCellFormula(s, at(7, row), fmt.Sprintf("Data!C%d+1", 2+r.Intn(8))))
				}
			case 4:
				must(f.SetCellFormula(s, at(7, row), []string{"1/0", "NA()", fmt.Sprintf("G%d", row+1), "SUM(C:C)", "COUNTIF(B:B,\"North\")"}[r.Intn(5)]))
			}
		}
		// In some sheets a column that looks through whole columns in every row. It has a
		// chance of its own, so that all else is what it was.
		units, _ := f.GetCellValue(s, at(3, top+1))
		price, _ := f.GetCellValue(s, at(4, top+1))
		more, _ := strconv.ParseFloat(price, 64)
		if own := rand.New(rand.NewSource(int64(rows*7919+top*31+i+len(units)) + int64(more*8)*1_000_003)); own.Intn(100) < 45 {
			forms := []string{`IF(MATCH(A#,$A$F:$A$L,0)=ROW()-T,"No","Yes")`, "COUNTIF($B$F:$B$L,B#)", "COUNTIF(B$F:B#,B#)", "SUMIFS($D$F:$D$L,$B$F:$B$L,B#,$C$F:$C$L,\">\"&C#)",
				"VLOOKUP(A#,$A$F:$E$L,3,FALSE)", "SUM(C$F:C#)", "SUMPRODUCT(($B$F:$B$L=B#)*$C$F:$C$L)", "LOOKUP(2,1/($B$F:$B$L=B#),$A$F:$A$L)", "RANK(C#,$C$F:$C$L)", "SUBTOTAL(9,C$F:C#)",
				"COUNTIF(B:B,B#)", "INDEX($D$F:$D$L,MATCH(A#,A$F:A$L,0))", "SUMIF(B:B,B#,D:D)", "C#/SUM($C$F:$C$L)", "SUMPRODUCT(--($C$F:$C$L>C#))", "AVERAGEIF($B$F:$B$L,B#,$E$F:$E$L)"}
			form := forms[own.Intn(len(forms))]
			for row := top + 1; row <= last; row++ {
				must(f.SetCellValue(s, at(7, row), nil))
				must(f.SetCellFormula(s, at(7, row), strings.NewReplacer("#", strconv.Itoa(row), "$F", "$"+strconv.Itoa(top+1), "$L", "$"+strconv.Itoa(last), "T,", strconv.Itoa(top)+",").Replace(form)))
			}
		}
		block := fmt.Sprintf("A%d:G%d", top, last)
		switch {
		case table:
			name, end := fmt.Sprintf("Table%d", i+1), last
			if chance(50) {
				end++
				totals[name] = 1
				must(f.SetCellValue(s, at(1, end), "Total"))
				must(f.SetCellFormula(s, at(5, end), "SUBTOTAL(109,"+name+"[Net])"))
			}
			must(f.AddTable(s, &excelize.Table{Range: fmt.Sprintf("A%d:G%d", top, end), Name: name, StyleName: []string{"TableStyleMedium2", "TableStyleLight9", ""}[r.Intn(3)], ShowRowStripes: ptr(chance(70))}))
			if chance(70) {
				calculated[name] = name + "[[#This Row],[Units]]*" + name + "[[#This Row],[Price]]"
				for row := top + 1; row <= last; row++ {
					must(f.SetCellFormula(s, at(5, row), calculated[name]))
				}
			}
		default:
			if chance(50) {
				must(f.SetCellValue(s, at(1, last+1), "Total"))
				must(f.SetCellFormula(s, at(3, last+1), fmt.Sprintf("SUM(C%d:C%d)", top+1, last)))
				must(f.SetCellFormula(s, at(5, last+1), fmt.Sprintf("SUBTOTAL(9,E%d:E%d)", top+1, last)))
			}
			if chance(30) { // a filter in use
				must(f.AutoFilter(s, block, []excelize.AutoFilterOptions{{Column: "B", Expression: "x == North"}}))
				for row := top + 1; row <= last; row++ {
					if v, _ := f.GetCellValue(s, at(2, row)); v != "North" {
						must(f.SetRowVisible(s, row, false))
					}
				}
			}
		}
		if chance(40) {
			must(f.SetColStyle(s, []string{"C", "D:E", "I", "A:G"}[r.Intn(4)], []int{yellow, money, percent}[r.Intn(3)]))
		}
		if chance(35) {
			row := 1 + r.Intn(last+2)
			must(f.SetRowStyle(s, row, row+r.Intn(3), []int{yellow, bold}[r.Intn(2)]))
		}
		if chance(50) {
			must(f.SetCellStyle(s, at(1, top), at(7, top), bold))
			must(f.SetCellStyle(s, at(4, top+1), at(5, last), money))
		}
		if chance(30) {
			from := top + 1 + r.Intn(max(1, rows-3))
			for row := from; row <= min(from+2, last); row++ {
				must(f.SetRowOutlineLevel(s, row, uint8(1+r.Intn(2))))
				if i%2 == 0 {
					must(f.SetRowVisible(s, row, false))
				}
			}
		}
		if chance(25) {
			must(f.SetColOutlineLevel(s, "D", 1))
			must(f.SetColOutlineLevel(s, "E", 1))
			if chance(50) {
				must(f.SetColVisible(s, "D:E", false))
			}
		}
		if chance(20) {
			must(f.SetRowVisible(s, 1+r.Intn(last), false))
		}
		if chance(20) {
			must(f.SetColVisible(s, []string{"B", "G", "H:J"}[r.Intn(3)], false))
		}
		if chance(40) {
			must(f.SetColWidth(s, "A", "B", 9+float64(r.Intn(20))))
			must(f.SetRowHeight(s, 1+r.Intn(last+1), 12+float64(r.Intn(30))))
		}
		if chance(25) && !table {
			row := last + 3
			must(f.SetCellValue(s, at(2, row), "joined"))
			must(f.MergeCell(s, at(2, row), at(3+r.Intn(2), row+r.Intn(3))))
		}
		for k := range r.Intn(3) {
			must(f.AddComment(s, excelize.Comment{Cell: at(1+k*3+r.Intn(3), 1+r.Intn(last)), Author: "Ann", Paragraph: []excelize.RichTextRun{{Text: "look here"}}}))
		}
		if chance(30) {
			must(f.SetCellHyperLink(s, at(1, top+1), "https://example.com/a?b=1&c=2", "External"))
			must(f.SetCellHyperLink(s, at(2, top+2), "Data!A1", "Location"))
		}
		if chance(35) {
			dv := excelize.NewDataValidation(true)
			dv.Sqref = fmt.Sprintf("B%d:B%d", top+1, last)
			must(dv.SetDropList([]string{"North", "South", "East"}))
			must(f.AddDataValidation(s, dv))
		}
		if chance(35) {
			must(f.SetConditionalFormat(s, fmt.Sprintf("C%d:C%d", top+1, last), []excelize.ConditionalFormatOptions{
				{Type: "cell", Criteria: ">", Value: "20", Format: ptr(condStyle(f, must))}}))
		}
		if chance(20) {
			must(f.SetConditionalFormat(s, fmt.Sprintf("D%d:D%d", top+1, last), []excelize.ConditionalFormatOptions{
				[]excelize.ConditionalFormatOptions{
					{Type: "data_bar", Criteria: "=", MinType: "min", MaxType: "max", BarColor: "#638EC6"},
					{Type: "2_color_scale", Criteria: "=", MinType: "min", MaxType: "max", MinColor: "#F8696B", MaxColor: "#63BE7B"},
					{Type: "formula", Criteria: fmt.Sprintf("=$C%d>10", top+1), Format: ptr(condStyle(f, must))}}[r.Intn(3)]}))
		}
		if chance(25) {
			must(f.AddChart(s, at(10, 3), &excelize.Chart{Type: []excelize.ChartType{excelize.Col, excelize.Line}[r.Intn(2)], Series: []excelize.ChartSeries{{
				Name: quoted(s) + "!$C$" + strconv.Itoa(top), Categories: fmt.Sprintf("%s!$A$%d:$A$%d", quoted(s), top+1, last), Values: fmt.Sprintf("%s!$C$%d:$C$%d", quoted(s), top+1, last)}}}))
		}
		if chance(15) {
			must(f.AddSparkline(s, &excelize.SparklineOptions{Location: []string{at(9, top+1)}, Range: []string{fmt.Sprintf("%s!C%d:D%d", quoted(s), top+1, top+1)}}))
		}
		if chance(30) {
			must(f.SetPanes(s, &excelize.Panes{Freeze: true, YSplit: top, TopLeftCell: at(1, top+1), ActivePane: "bottomLeft"}))
		}
		if chance(40) {
			must(f.SetDefinedName(&excelize.DefinedName{Name: fmt.Sprintf("Units_%d", i), RefersTo: fmt.Sprintf("%s!$C$%d:$C$%d", quoted(s), top+1, last)}))
			must(f.SetCellFormula(names[r.Intn(len(names))], at(9, last), fmt.Sprintf("SUM(Units_%d)", i)))
		}
		if i > 0 {
			must(f.SetCellFormula(s, at(9, 1), "SUM(Data!C2:C6)"))
			must(f.SetCellFormula("Data", at(11, i), "MAX("+quoted(s)+"!D:D)"))
		}
		if chance(15) && i > 0 {
			must(f.SetSheetVisible(s, false))
		}
	}
	if failed != nil {
		return nil, failed
	}
	var b bytes.Buffer
	if err := f.Write(&b); err != nil {
		return nil, err
	}
	bare := chance(15)
	data, err := respelled(b.Bytes(), func(part, text string) string {
		switch {
		case strings.HasPrefix(part, "xl/tables/"):
			name := tableName.FindStringSubmatch(text)[1]
			if f := calculated[name]; f != "" {
				text = netColumn.ReplaceAllString(text, `<tableColumn$1 name="Net"$2><calculatedColumnFormula>`+f+`</calculatedColumnFormula></tableColumn>`)
			}
			if totals[name] > 0 {
				text = strings.Replace(text, "<table ", `<table totalsRowCount="1" `, 1)
				text = strings.Replace(text, ` totalsRowShown="0"`, "", 1)
				text = tableFilter.ReplaceAllStringFunc(text, func(s string) string { // which leaves the total row out
					m := tableFilter.FindStringSubmatch(s)
					n, _ := strconv.Atoi(m[2])
					return m[1] + strconv.Itoa(n-1) + `"`
				})
				text = strings.Replace(text, `name="Name"`, `name="Name" totalsRowLabel="Total"`, 1)
				text = strings.Replace(text, `name="Net"`, `name="Net" totalsRowFunction="sum"`, 1)
			}
		case bare && strings.HasPrefix(part, "xl/worksheets/sheet"):
			text = unnumbered(text)
		}
		return text
	})
	if err != nil || chance(50) {
		return data, err
	}
	// As Excel leaves it, with the results in it: they are those of sheets, whose file
	// is only read for them.
	return resultsIn(data)
}

func ptr[T any](v T) *T { return &v }

func condStyle(f *excelize.File, must func(error)) int {
	n, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Color: "9A0511"}, Fill: excelize.Fill{Type: "pattern", Color: []string{"FEC7CE"}, Pattern: 1}})
	must(err)
	return n
}

var (
	tableName   = regexp.MustCompile(`<table [^>]*?\bname="([^"]+)"`)
	tableFilter = regexp.MustCompile(`(<autoFilter ref="[A-Z]+\d+:[A-Z]+)(\d+)"`)
	netColumn   = regexp.MustCompile(`<tableColumn([^>]*?) name="Net"([^>/]*)(?:/>|></tableColumn>)`)
	rowNumber   = regexp.MustCompile(`<row r="(\d+)"`)
	wholeRow    = regexp.MustCompile(`<row r="\d+"[^>]*?(?:/>|>.*?</row>)`)
	rowSays     = regexp.MustCompile(`^<row [^>]*(?:hidden|ht|s|outlineLevel|collapsed)="`)
	cellNumber  = regexp.MustCompile(`<c r="([A-Z]+)(\d+)"`)
)

// unnumbered takes the r of rows and their cells off, where both follow the ones before.
//
// A row keeps all of its numbers where a cell of it is out of line, or where the row has a
// height, a style, a group or is hidden, though a file may leave them out there too: today's
// editors lose what stands in such a row (three faults of today):
//
//	<row hidden="1" ht="40" customHeight="1" outlineLevel="1"><c><v>2</v></c></row>, and any
//	edit of the full editor (style S!C1 bold): the row shows, and its height and group are gone
//
//	<row><c><v>1</v></c><c r="K1"><v>2</v></c></row>, and rows insert S!1: the streaming
//	editor moves K1 to K2 and leaves its row without a number, the first
//	<row><c/><c r="C6"><v>30</v></c><c><v>7</v></c></row>, and any edit: the full editor
//	puts 7 in C6, and 30 is lost
//
// mixedNumbers has them made all the same, once those are mended.
func unnumbered(text string) string {
	const mixedNumbers = false
	at := 0
	return wholeRow.ReplaceAllStringFunc(text, func(s string) string {
		n, _ := strconv.Atoi(rowNumber.FindStringSubmatch(s)[1])
		inLine := n == at+1 && (mixedNumbers || !rowSays.MatchString(s))
		at = n
		col := 0
		out := cellNumber.ReplaceAllStringFunc(s, func(c string) string {
			k, _ := excelize.ColumnNameToNumber(cellNumber.FindStringSubmatch(c)[1])
			next := k == col+1
			if col = k; next {
				return "<c"
			}
			inLine = inLine && mixedNumbers
			return c
		})
		if !inLine {
			return s
		}
		return rowNumber.ReplaceAllString(out, "<row")
	})
}

// respelled gives a workbook with its parts' text changed.
func respelled(data []byte, change func(part, text string) string) ([]byte, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		r, err := zf.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		w, err := zw.Create(zf.Name)
		if err != nil {
			return nil, err
		}
		if _, err := io.WriteString(w, change(zf.Name, string(b))); err != nil {
			return nil, err
		}
	}
	err = zw.Close()
	return out.Bytes(), err
}

var formulaCell = regexp.MustCompile(`<c( r="([A-Z]+\d+)"[^>]*)>(<f(?:[^>]*/>|[^>]*>[^<]*</f>))(?:<v></v>|<v/>)?</c>`)

// resultsIn puts results beside the formulas that have none.
func resultsIn(data []byte) ([]byte, error) {
	w, err := sheets.Open("made.xlsx", data)
	if err != nil {
		return nil, err
	}
	names := w.Sheets()
	return respelled(data, func(part, text string) string {
		n, err := strconv.Atoi(strings.TrimSuffix(strings.TrimPrefix(part, "xl/worksheets/sheet"), ".xml"))
		if err != nil || n > len(names) {
			return text
		}
		return formulaCell.ReplaceAllStringFunc(text, func(s string) string {
			m := formulaCell.FindStringSubmatch(s)
			p, ok := sheets.At(sheets.Place{Sheet: names[n-1], Row: 1, Col: 1}.String())
			if !ok {
				return s
			}
			p.Col, p.Row, _ = excelize.CellNameToCoordinates(m[2])
			c := w.Cell(p)
			attrs := cellType.ReplaceAllString(m[1], "")
			switch c.Kind {
			case sheets.Number:
				return fmt.Sprintf("<c%s>%s<v>%s</v></c>", attrs, m[3], strconv.FormatFloat(c.Number, 'g', -1, 64))
			case sheets.Text:
				return fmt.Sprintf(`<c%s t="str">%s<v>%s</v></c>`, attrs, m[3], strings.NewReplacer("&", "&amp;", "<", "&lt;").Replace(c.Text))
			case sheets.Error:
				return fmt.Sprintf(`<c%s t="e">%s<v>%s</v></c>`, attrs, m[3], c.Text)
			}
			return s
		})
	})
}

var cellType = regexp.MustCompile(` t="[^"]*"`)

// Every made workbook opens, holds what it should, and there is something of each kind.
func TestSamenessBooks(t *testing.T) {
	seen := map[string]int{}
	books := int64(60)
	if sheets.RaceSlow > 1 {
		books = 10
	}
	for seed := range books {
		data, err := madeBook(rand.New(rand.NewSource(seed)))
		if err != nil {
			t.Fatalf("made %d: %v", seed, err)
		}
		w, err := sheets.Open("made.xlsx", data)
		if err != nil {
			t.Fatalf("made %d: %v", seed, err)
		}
		for _, sheet := range w.Sheets() {
			v, err := w.View(sheet)
			if err != nil {
				t.Fatalf("made %d: %v", seed, err)
			}
			for what, n := range map[string]int{"merged": len(v.Merged), "tables": len(v.Tables), "charts": len(v.Charts), "sparklines": len(v.Sparklines), "notes": len(v.Notes),
				"links": len(v.Links), "validations": len(v.Validations), "rules": len(v.Rules), "filters": v.Filter.Row2, "frozen": v.FrozenRows} {
				if n > 0 {
					seen[what]++
				}
			}
			for _, x := range v.Tables {
				if x.Totals {
					seen["totals"]++
				}
			}
			for _, l := range append(v.Rows, v.Cols...) {
				if l.Hidden {
					seen["hidden"]++
				}
				if l.Level > 0 {
					seen["grouped"]++
				}
			}
		}
		if err := okForExcel(data); err != nil {
			t.Errorf("made %d: %v", seed, err)
		}
	}
	for _, what := range []string{"merged", "tables", "charts", "sparklines", "notes", "links", "validations", "rules", "filters", "frozen", "totals", "hidden", "grouped"} {
		if seen[what] < 3 && books == 60 {
			t.Errorf("%d sheets have %s", seen[what], what)
		}
	}
	t.Log(seen)
}
