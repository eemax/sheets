package sheets

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"fmt"
	"runtime"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/xlsx"
)

// Files that are odd and whole, files that are neither, and words that are read two ways:
// each once ended the program, lost a value or said what was not so.

const plainStyles = `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`

// rawBook zips a workbook of these styles and sheets: a name, what is in <worksheet>, and so on.
func rawBook(t testing.TB, styles string, sheets ...string) []byte {
	t.Helper()
	const ns, rel = ` xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`, `http://schemas.openxmlformats.org/officeDocument/2006/relationships`
	const ct, pkg = `application/vnd.openxmlformats-officedocument.spreadsheetml.`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
	var b bytes.Buffer
	z := zip.NewWriter(&b)
	put := func(name, s string) { w, _ := z.Create(name); w.Write([]byte(s)) }
	types, list, rels := "", "", ""
	for i := 0; i < len(sheets); i += 2 {
		n := i/2 + 1
		types += fmt.Sprintf(`<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="%sworksheet+xml"/>`, n, ct)
		list += fmt.Sprintf(`<sheet name="%s" sheetId="%d" r:id="rId%d"/>`, sheets[i], n, n)
		rels += fmt.Sprintf(`<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>`, n, rel, n)
		put(fmt.Sprintf("xl/worksheets/sheet%d.xml", n), `<worksheet`+ns+`>`+sheets[i+1]+`</worksheet>`)
	}
	put("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="`+ct+`sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="`+ct+`styles+xml"/>`+types+`</Types>`)
	put("_rels/.rels", pkg+`<Relationship Id="rId1" Type="`+rel+`/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
	put("xl/_rels/workbook.xml.rels", pkg+rels+`<Relationship Id="rId99" Type="`+rel+`/styles" Target="styles.xml"/></Relationships>`)
	put("xl/workbook.xml", `<workbook`+ns+` xmlns:r="`+rel+`"><sheets>`+list+`</sheets></workbook>`)
	put("xl/styles.xml", `<styleSheet`+ns+`>`+styles+`</styleSheet>`)
	z.Close()
	return b.Bytes()
}

func data(rows string) string { return `<sheetData>` + rows + `</sheetData>` }

// plainRows are n rows from row on, each with its number in A.
func plainRows(from, n int) string {
	var b strings.Builder
	for i := from; i < from+n; i++ {
		fmt.Fprintf(&b, `<row r="%d"><c r="A%d"><v>%d</v></c><c r="B%d" t="inlineStr"><is><t>text %d</t></is></c></row>`, i, i, i, i, i)
	}
	return b.String()
}

func mustOpen(t testing.TB, b []byte) *Workbook {
	t.Helper()
	w, err := Open("S.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	return w
}

// Go on a machine of one processor (a container's limit counts) keeps every row too.
func TestRowsKeptOnOneProcessor(t *testing.T) {
	var in strings.Builder
	for i := 1; i <= 5000; i++ {
		fmt.Fprintf(&in, "%d\tname %d\n", i, i)
	}
	defer runtime.GOMAXPROCS(runtime.GOMAXPROCS(1))
	w, _ := New("Big.xlsx")
	c, err := w.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()})
	if err != nil {
		t.Fatal(err)
	}
	b, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	if held, saved := c.After.Used("S").Row2, mustOpen(t, b).Used("S").Row2; held != 5000 || saved != 5000 {
		t.Errorf("%q: %d rows held, %d in the file", strings.SplitN(c.Said[0].Text, "\n", 2)[0], held, saved)
	}
}

// A date-time as openpyxl writes it with iso_dates is that moment, not an empty cell.
func TestISODateTimesAreRead(t *testing.T) {
	w := mustOpen(t, rawBook(t, plainStyles, "S", data(`<row r="1"><c r="A1" t="d"><v>2026-01-02T03:04:05</v></c><c r="B1" t="d"><v>03:04:05</v></c></row>`)))
	for c, want := range []float64{46024.12783564815, 0.12783564814814815} {
		if got := w.Cell(Place{"S", 1, c + 1}); max(got.Number-want, want-got.Number) > 1e-9 {
			t.Errorf("column %d: kind %q, number %v, not %v", c+1, got.Kind, got.Number, want)
		}
	}
	c, err := w.Run(Cmd("set", "S!D1", "=A1+1"))
	if err != nil {
		t.Fatal(err)
	}
	if got := c.After.Cell(Place{"S", 1, 4}).Number; got < 46025 {
		t.Errorf("=A1+1 is %v", got)
	}
}

// A broken part is refused, whichever it is and however the file is opened: the program goes on.
func TestBrokenPartIsAnError(t *testing.T) {
	for _, before := range []string{`<?>`, `<!>`, `<`, `<!-->`, `<![CDATA[`} {
		b := rawBook(t, plainStyles, "S", before+data(plainRows(1, 3)))
		if _, err := Open("S.xlsx", b); err == nil && before != "<!>" {
			t.Errorf("%q before the rows is taken", before)
		}
		w, err := Begin("S.xlsx", b)
		if err == nil {
			w.First("S")
			w.Cell(Place{"S", 1, 1})
			w.Wait()
		}
	}
}

// A command says what is wrong; it never takes the program down.
func TestStylesLeftOutOfAHeldWorkbook(t *testing.T) {
	noName := strings.Replace(plainStyles, `<font><sz val="11"/><name val="Calibri"/></font>`, `<font/>`, 1)
	noStyles := plainStyles[:strings.Index(plainStyles, "<cellStyles")]
	for _, c := range [][2]string{{noName, "note S!A1 hi"}, {noName, "fmt"}, {noStyles, "fmt"}} {
		func() {
			defer func() {
				if p := recover(); p != nil {
					t.Errorf("%s: panic: %v", c[1], p)
				}
			}()
			cmds, _ := Parse(c[1])
			if _, err := mustOpen(t, rawBook(t, c[0], "S", data(plainRows(1, 2)))).Run(cmds...); err != nil {
				t.Error(err)
			}
		}()
	}
}

// Months of which some are short and some long have no list in common.
func TestMonthsShortAndLongEndTheirList(t *testing.T) {
	defer func() {
		if p := recover(); p != nil {
			t.Errorf("panic: %v", p)
		}
	}()
	if _, err := asks(t, "t.xlsx", "Month\nMay\nJune\nJul\n").Run(Cmd("fill", "S!A2:A8")); err != nil {
		t.Error(err)
	}
}

// A value in quotes is that text, a * or ? in it too, after <> as after =.
func TestQuotedConditionIsItsText(t *testing.T) {
	w := asks(t, "t.xlsx", "Answer\tN\n?\t1\ny\t2\nn\t3\n10*20\t4\n10x20\t5\n")
	for _, c := range []struct {
		cond string
		want []int
	}{{`Answer = "?"`, []int{2}}, {`Answer <> "?"`, []int{3, 4, 5, 6}}, {`Answer <> "10*20"`, []int{2, 3, 4, 6}}} {
		if f, err := w.Filter("S", Condition{Words: c.cond}); err != nil || !slices.Equal(f.Rows, c.want) {
			t.Errorf("%s: %v (%v), not %v", c.cond, f.Rows, err, c.want)
		}
	}
}

// Rows need not say their number: they keep what they have all the same.
func TestRowsWithoutNumbersKeepWhatTheyHave(t *testing.T) {
	w := mustOpen(t, rawBook(t, plainStyles, "S", data(`<row><c><v>1</v></c></row><row hidden="1"><c><v>2</v></c></row><row ht="40" customHeight="1"><c><v>3</v></c></row>`)))
	before, _ := w.View("S")
	for _, line := range []string{"set S!B1 5", "style S!A1 bold", "note S!A1 hi", "view S --freeze 1", "sheet copy S T", "copy S!A1:A3 S!C1", "fmt"} {
		cmds, _ := Parse(line)
		c, err := w.Run(cmds...)
		if err != nil {
			t.Fatal(err)
		}
		if after, _ := c.After.View("S"); fmt.Sprint(before.Rows) != fmt.Sprint(after.Rows) {
			t.Errorf("%s: rows were %v, and are %v", line, before.Rows, after.Rows)
		}
	}
}

// What First does not know yet it does not give as known.
func TestFirstSaysProtectionIsUnread(t *testing.T) {
	b := rawBook(t, plainStyles, "S", data(plainRows(1, 3000))+`<sheetProtection sheet="1"/>`)
	goOn := held(t, 4)
	w, err := Begin("S.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	first, err := w.First("S")
	if err != nil {
		t.Fatal(err)
	}
	read, early := first.Read, first.Protected
	goOn()
	if v, _ := w.View("S"); v.Protected != early && !first.ProtectedUnread || v.ProtectedUnread {
		t.Errorf("read to row %d, First says Protected %v; View says %v", read, early, v.Protected)
	}
}

// What a held workbook took can be saved.
func TestWhatIsTakenIsSaved(t *testing.T) {
	const a1 = `<row r="1"><c r="A1"><v>1</v></c></row>`
	for _, rows := range []string{`<x/>` + a1, a1 + `</row><row r="2"><c r="A2"><v>2</v></c></row>`, a1 + `</v></c><row r="2"><c r="A2"><v>2</v></c></row>`, `<row r="1"><c r="A1"><v>1</v></v></c></row>`, `<row r="1"><c r="A1"><v>1</c></row>`,
		`<row r="1"><c r="A1"><c r="B1"><v>1</v></c></c></row>`, `<row r="1"><c r="A1"><f>1+1<v>2</v></f></c></row>`, a1 + `<row r="2"><c r="A2"><v>2</v></c>`, a1 + `<c r="A2"><v>2</v></c>`, a1 + `x<row r="2"><c r="A2"><v>2</v></c></row>`} {
		c, err := mustOpen(t, rawBook(t, plainStyles, "S", data(rows))).Run(Cmd("set", "S!C1", "5"))
		if err != nil {
			continue // refused, as the command line does
		}
		if _, err := c.After.Bytes(); err != nil {
			t.Errorf("%q was said, and then: %v", strings.TrimSpace(c.Said[0].Text), err)
		}
	}
}

// A sheet is found by its name while it is read as it is once it is.
func TestSheetsFoundByNameWhileRead(t *testing.T) {
	for _, c := range []struct {
		sheets []string
		ask    string
	}{{[]string{"İzmir", "izmir"}, "izmir"}, {[]string{"Πελάτες"}, "ΠΕΛΆΤΕΣ"}, {[]string{"İthalat"}, "ithalat"}} {
		func() {
			parts := []string{c.sheets[0], data(plainRows(1, 3000))}
			if len(c.sheets) > 1 {
				parts = append(parts, c.sheets[1], data(`<row r="1"><c r="A1"><v>777</v></c></row>`))
			}
			b := rawBook(t, plainStyles, parts...)
			p := Place{c.ask, 1, 1}
			want := mustOpen(t, b).Cell(p).Shown()
			goOn := held(t, 40)
			w, err := Begin("S.xlsx", b)
			if err != nil {
				t.Fatal(err)
			}
			defer func() { goOn(); w.Wait() }()
			time.Sleep(50 * time.Millisecond)
			if has, got := w.Has(Area{c.ask, 1, 1, 1, 1}), w.Cell(p).Shown(); has && got != want {
				t.Errorf("%q asked of %q: %q while read, %q once read", c.ask, c.sheets, got, want)
			}
			if len(c.sheets) > 1 || want != "" {
				return
			}
			defer func() {
				if p := recover(); p != nil {
					t.Errorf("%q asked of %q: First panics: %v", c.ask, c.sheets, p)
				}
			}()
			w.First(c.sheets[0])
			w.First(c.ask)
		}()
	}
}

// A damaged entry of the zip is an error, not an empty sheet.
func TestDamagedEntryIsAnError(t *testing.T) {
	b := rawBook(t, plainStyles, "S", data(plainRows(1, 30)), "T", data(plainRows(1, 50)))
	at := bytes.LastIndex(b, []byte("xl/worksheets/sheet2.xml")) - 46 // in the zip's directory
	binary.LittleEndian.PutUint32(b[at+24:], 100000)
	if w, err := Open("S.xlsx", b); err == nil && w.Used("T").Row2 != 50 {
		t.Errorf("no error, and T holds %v of its 50 rows", w.Used("T"))
	}
}

// The number of a shared formula may be used again.
func TestSharedFormulaNumberUsedAgain(t *testing.T) {
	f := func(r, si int, m string) string {
		return fmt.Sprintf(`<row r="%d"><c r="A%d"><f t="shared" si="%d">%s</f><v>1</v></c></row>`, r, r, si, m)
	}
	rows := f(1, 0, "B1+1") + f(2, 1, "B2+2") + plainRows(3, 4000) + f(5000, 0, "C5000+3") + f(5001, 1, "C5001+4") + plainRows(5002, 4000) + f(10000, 0, "")
	if got := mustOpen(t, rawBook(t, plainStyles, "S", data(rows))).Cell(Place{"S", 10000, 1}).Formula; got != "=C10000+3" {
		t.Errorf("A10000 is %s", got)
	}
}

// A row put in under one that is 0 high can be seen, with either editor.
func TestRowUnderAFlatOneIsSeen(t *testing.T) {
	b := rawBook(t, plainStyles, "S", data(`<row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="0" customHeight="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>`))
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		c, err := mustOpen(t, b).Run(Cmd("rows", "insert", "S!3"))
		if err != nil {
			t.Fatal(err)
		}
		v, _ := c.After.View("S")
		for _, l := range v.Rows {
			if l.From <= 3 && 3 <= l.To && l.Hidden {
				t.Errorf("SHEETS_STREAM=%s: the new row 3 is hidden", mode)
			}
		}
	}
}

// A filter's value is written as a shared string is: _x000D_ is a carriage return.
func TestFilterValueIsUnescaped(t *testing.T) {
	b := rawBook(t, plainStyles, "S", data(`<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>a_x000D_&#10;b</t></is></c></row><row r="3" hidden="1"><c r="A3" t="inlineStr"><is><t>c</t></is></c></row>`)+
		`<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="a_x000D_&#10;b"/></filters></filterColumn></autoFilter>`)
	c, err := mustOpen(t, b).Run(Cmd("filter", "S", "--reapply"))
	if err != nil {
		t.Fatal(err)
	}
	if fs, _ := c.After.Filters("S"); !slices.Equal(fs[0].Rows, []int{2}) {
		t.Errorf("applied again it shows %v, not row 2", fs[0].Rows)
	}
}

// A cell of two lines is found by every condition.
func TestConditionOfTwoLines(t *testing.T) {
	c, err := asks(t, "t.xlsx", "Name\tN\nx\t1\nb\t2\n").Run(Cmd("set", "S!A2", "a\nb"))
	if err != nil {
		t.Fatal(err)
	}
	for _, cond := range []string{"Name = \"a\nb\"", "Name contains \"a\nb\"", "Name in \"a\nb\""} {
		if f, err := c.After.Filter("S", Condition{Words: cond}); err != nil || !slices.Equal(f.Rows, []int{2}) {
			t.Errorf("%q: %.60v", cond, err)
		}
	}
}

// What a filter was set with in words has words when it is read back.
func TestConditionsReadBackInWords(t *testing.T) {
	for _, cond := range []string{`Slot <> "10:30"`, `Slot in "> 5 and < 9"`, `Slot begins with "a "`} {
		c, err := asks(t, "t.xlsx", "Slot\tN\nx\t1\ny\t2\nab\t3\na b\t4\n").Run(Cmd("set", "S!A2", "> 5 and < 9"), Cmd("set", "S!A3", "'10:30"), Cmd("filter", "S", cond))
		if err != nil {
			t.Fatal(err)
		}
		if fs, _ := c.After.Filters("S"); fs[0].Conditions[0].Words == "" {
			t.Errorf("%s: no words, says %q", cond, fs[0].Conditions[0].Says)
		}
	}
}

// A sheet copied with its filter has the filter's name too.
func TestCopiedFilterHasItsName(t *testing.T) {
	c, err := asks(t, "t.xlsx", "Name\tN\na\t1\nb\t2\n").Run(Cmd("filter", "S", "N > 1"), Cmd("sheet", "copy", "S", "T"))
	if err != nil {
		t.Fatal(err)
	}
	b, _ := c.After.Bytes()
	z, _ := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	f, _ := z.Open("xl/workbook.xml")
	var x bytes.Buffer
	x.ReadFrom(f)
	if n := strings.Count(x.String(), "_xlnm._FilterDatabase"); n != 2 {
		t.Errorf("%d filter names for two sheets with a filter", n)
	}
}

// A day before every year has no word, as one after 9999 has none.
func TestNoWordForADayThereIsNot(t *testing.T) {
	c, err := asks(t, "t.xlsx", "Name\tDue\na\t2026-03-05\nb\t2026-03-06\n").Run(Cmd("set", "S!B3", "123456789012345"), Cmd("style", "S!B3", "format=yyyy-mm-dd"))
	if err != nil {
		t.Fatal(err)
	}
	list, _ := c.After.Choices("S", "Due")
	for _, x := range list {
		if x.Word == "" {
			continue
		}
		if _, err := c.After.Filter("S", Condition{Words: "Due in " + x.Word}); err != nil {
			t.Errorf("the word %q finds nothing", x.Word)
		}
	}
}

// A code name is no beginning of the rows.
func TestCodeNameIsNoBeginningOfRows(t *testing.T) {
	v, err := mustOpen(t, rawBook(t, plainStyles, "S", `<sheetPr codeName="sheetData"/><sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>`+data(plainRows(1, 9000)))).View("S")
	if err != nil {
		t.Fatal(err)
	}
	if last := v.Rows[len(v.Rows)-1].To; last != 9000 {
		t.Errorf("rows after %d are taken for hidden", last)
	}
}

// A cell without its reference may begin a shared formula.
func TestSharedFormulaFromACellWithoutReference(t *testing.T) {
	defer xlsx.Pieces(4000, nil)()
	b := rawBook(t, plainStyles, "S", data(`<row r="1"><c r="A1"><v>1</v></c><c><f t="shared" ref="B1:B300" si="0">A1*2</f><v>2</v></c></row>`+plainRows(2, 200)+`<row r="300"><c r="B300"><f t="shared" si="0"/><v>1</v></c></row>`+plainRows(301, 100)))
	if got := mustOpen(t, b).Cell(Place{"S", 300, 2}).Formula; got != "=A300*2" {
		t.Errorf("B300 is %s", got)
	}
}

// First lists no row after those read.
func TestFirstListsNoRowUnread(t *testing.T) {
	var b strings.Builder
	for i := 1; i <= 3000; i++ {
		fmt.Fprintf(&b, `<row r="%d" ht="%d" customHeight="1"><c r="A%d"><v>1</v></c></row>`, i, 15+i%2, i)
	}
	goOn := held(t, 4)
	w, err := Begin("S.xlsx", rawBook(t, plainStyles, "S", data(b.String())))
	if err != nil {
		t.Fatal(err)
	}
	defer func() { goOn(); w.Wait() }()
	v, err := w.First("S")
	if err != nil {
		t.Fatal(err)
	}
	if last := v.Rows[len(v.Rows)-1].To; last > v.Read {
		t.Errorf("read to row %d, and Rows lists row %d", v.Read, last)
	}
}

// A cell that holds what no cell may (a date that is none) is unknown, not empty: it
// stays through edits beside it, and what would lose it is refused.
func TestUnreadableCellIsNotLost(t *testing.T) {
	rows := `<row r="1"><c r="A1" t="inlineStr"><is><t>Due</t></is></c><c r="B1" t="inlineStr"><is><t>N</t></is></c></row>` +
		`<row r="2"><c r="A2" t="d"><v>soon</v></c><c r="B2"><v>2</v></c></row><row r="3"><c r="A3" t="d"><v>2026-01-02</v></c><c r="B3"><v>1</v></c></row>`
	b := rawBook(t, plainStyles, "S", data(rows))
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, line := range []string{"sort S N", "sort S Due", "copy S!A2 S!D2", "copy S!A2:B3 S!D2 --values", "move S!A2 S!D2", "fill S!A2:A6"} {
			cmds, _ := Parse(line)
			if _, err := mustOpen(t, b).Run(cmds...); err == nil || !strings.Contains(err.Error(), "A2") {
				t.Errorf("SHEETS_STREAM=%s: %s: %v", mode, line, err)
			}
		}
		for _, line := range []string{"set S!C1 5", "rows insert S!3", "copy S!A2 S!D2 --format", "copy S!B2 S!D2", "style S!A2 bold"} {
			cmds, _ := Parse(line)
			c, err := mustOpen(t, b).Run(cmds...)
			if err != nil {
				t.Errorf("SHEETS_STREAM=%s: %s: %v", mode, line, err)
				continue
			}
			out, err := c.After.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			if part := partOf(t, out, "xl/worksheets/sheet1.xml"); !strings.Contains(part, "<v>soon</v>") {
				t.Errorf("SHEETS_STREAM=%s: %s: what A2 held is gone", mode, line)
			}
		}
	}
}

// partOf is a part of a workbook, as text.
func partOf(t *testing.T, book []byte, name string) string {
	t.Helper()
	z, err := zip.NewReader(bytes.NewReader(book), int64(len(book)))
	if err != nil {
		t.Fatal(err)
	}
	f, err := z.Open(name)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	var x bytes.Buffer
	if _, err := x.ReadFrom(f); err != nil {
		t.Fatal(err)
	}
	return x.String()
}

// Dates go to the last day of 9999, typed, read from CSV and in a filter's words.
func TestDatesToTheLastDay(t *testing.T) {
	for day, want := range map[string]float64{"2192-04-08": 106751, "2192-04-09": 106752, "2300-01-01": 146099, "9999-12-31": 2958465} {
		for _, mode := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", mode)
			c, err := asks(t, "t.xlsx", "Due\tN\n"+day+"\t1\n2026-01-01\t2\n").Run(Cmd("set", "S!E1", day), Cmd("set", "S!F1", "=E1"))
			if err != nil {
				t.Fatal(err)
			}
			for _, p := range []Place{{"S", 2, 1}, {"S", 1, 5}, {"S", 1, 6}} {
				if got := c.After.Cell(p); got.Number != want {
					t.Errorf("SHEETS_STREAM=%s: %s in %v is %v (%s), not %v", mode, day, p, got.Number, got.Shown(), want)
				}
			}
			if f, err := c.After.Filter("S", Condition{Words: "Due = " + day}); err != nil {
				t.Errorf("Due = %s: %v", day, err)
			} else if !slices.Equal(f.Rows, []int{2}) {
				t.Errorf("Due = %s finds %v", day, f.Rows)
			}
		}
	}
}

// A formula nested without end, which no program writes, is not worked out: what calls
// itself for each level would end the program, and nothing catches that.
func TestFormulaNestedWithoutEnd(t *testing.T) {
	const n = 400_000
	for name, f := range map[string]string{
		"IF":     strings.Repeat("IF(1,", n) + "1" + strings.Repeat(")", n),
		"(":      strings.Repeat("(", n) + "1" + strings.Repeat(")", n),
		"-":      strings.Repeat("-", 2*n) + "1",
		"+":      "1" + strings.Repeat("+1", 2*n),
		"{":      strings.Repeat("{", n),
		"LAMBDA": strings.Repeat("LAMBDA(x,", n) + "1" + strings.Repeat(")", n),
	} {
		b := rawBook(t, plainStyles, "S", data(`<row r="1"><c r="A1"><f>`+f+`</f><v>1</v></c><c r="B1"><v>1</v></c></row>`))
		w, err := Open("S.xlsx", b)
		if err != nil {
			continue
		}
		w.ReadBy(Place{"S", 1, 2})
		c, err := w.Run(Cmd("set", "S!B1", "5"), Cmd("rows", "insert", "S!1"))
		if err != nil {
			t.Logf("%s: %.100v", name, err)
			continue
		}
		if _, err := c.After.Bytes(); err != nil {
			t.Logf("%s: %.100v", name, err)
		}
	}
}

// Two versions may hold a row once where its formula has no result in the file, which each
// works out for itself: what it comes to in each is compared all the same.
func TestSharedRowIsComparedByItsValues(t *testing.T) {
	const row = `<row r="%d"><c r="A%[1]d"><f>B1*%[1]d</f></c></row>`
	b := rawBook(t, plainStyles, "S", data(`<row r="1"><c r="B1"><v>2</v></c></row>`+fmt.Sprintf(row, 2)+fmt.Sprintf(row, 3)))
	c, err := mustOpen(t, b).Run(Cmd("set", "S!B1", "5"))
	if err != nil {
		t.Fatal(err)
	}
	before, err := c.Before.grid()
	if err != nil {
		t.Fatal(err)
	}
	now, err := c.After.grid()
	if err != nil {
		t.Fatal(err)
	}
	for r := 2; r <= 3; r++ { // as where the results are not kept
		now.Sheet("S").Set(r, 1, *before.Sheet("S").At(r, 1))
	}
	now.ShareRows(before)
	if !now.Sheet("S").SharesRow(before.Sheet("S"), 2) {
		t.Fatal("the row is not shared, and nothing is tried")
	}
	var told []Place
	for _, x := range c.Cells() {
		told = append(told, x.Place)
	}
	for r := 2; r <= 3; r++ {
		if !slices.Contains(told, Place{"S", r, 1}) {
			t.Errorf("A%d reads what was typed, and is not among the changes %v", r, told)
		}
	}
}
