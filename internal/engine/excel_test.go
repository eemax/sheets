package engine

import (
	"fmt"
	"math"
	"os"
	"path/filepath"
	stdslices "slices"
	"sort"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// Real Excel's answers, recorded in testdata/excel by scripts/oracle.sh
// record (docs/excel-oracle.md), hold the engine: offline, and long after
// the subscription they were asked with. Desktop Excel's is the answer;
// where Excel for the web gives another, the file has both.

const excelDir = "testdata/excel"

// excelBook is the workbook of the cases: the sheet D and those beside it, and
// a sheet of formulas per family.
type excelBook struct {
	data *excel.Data
	at   map[string]*excel.Case // by "family!B2"
	last map[string]int
	size map[string][2]int // of the sheets of data, by their upper-case names
}

func (b *excelBook) Cell(sheet string, row, col int) (Value, string) {
	if v, ok := b.data.At(sheet, row, col); ok {
		return fromExcel(v), ""
	}
	if c := b.at[sheet+"!"+grid.CellName(row, col)]; c != nil {
		kind := excel.Plain
		if c.Dynamic {
			kind = excel.Dynamic
		}
		text := excel.Unfold(c.Formula, kind)
		return Value{}, formula.FromFile(formula.ToFile(text))
	}
	return Value{}, ""
}

func (b *excelBook) Extent(sheet string) (int, int, bool) {
	if s, ok := b.size[strings.ToUpper(sheet)]; ok {
		return s[0], s[1], true
	}
	n, ok := b.last[sheet]
	return n, 2, ok
}

func (b *excelBook) Start(sheet string) (int, int) {
	rows, cols, _ := b.Extent(sheet)
	row, col := rows, cols
	for r := 1; r <= rows; r++ {
		for c := 1; c <= cols; c++ {
			if v, text := b.Cell(sheet, r, c); v.Kind != Empty || text != "" {
				row, col = min(row, r), min(col, c)
			}
		}
	}
	return row, col
}

func (b *excelBook) Name(name, _ string) (string, bool) {
	for _, d := range append([]*excel.Data{b.data}, b.data.More...) {
		for _, n := range d.Names {
			if strings.EqualFold(n.Name, name) {
				return formula.FromFile(formula.ToFile(n.Ref)), true
			}
		}
	}
	return "", false
}

func (b *excelBook) ArrayAt(sheet string, row, col int) (int, int, Area, bool) {
	for r := row; r > 0 && r > row-40; r-- { // the cases stand in column B, up to 40 rows apart when they spill
		c := b.at[sheet+"!"+grid.CellName(r, 2)]
		if c == nil {
			continue
		}
		if a := (Area{r, 2, r + len(c.Want) - 1, 1 + len(c.Want[0])}); c.Dynamic && row <= a.R2 && col >= 2 && col <= a.C2 {
			return r, 2, a, true
		}
		break
	}
	return 0, 0, Area{}, false
}

func fromExcel(v excel.Value) Value {
	switch v.Kind {
	case excel.Number:
		return num(v.Num)
	case excel.Text:
		return str(v.Str)
	case excel.Bool:
		return boolean(v.Bool)
	case excel.Error:
		return errv(v.Str)
	}
	return Value{}
}

func toExcel(v Value) excel.Value {
	switch v.Kind {
	case Number:
		if math.IsInf(v.Num, 0) || math.IsNaN(v.Num) {
			return excel.Err(ErrNum) // as sheets stores it
		}
		return excel.Num(v.Num)
	case Text:
		return excel.Str(v.Str)
	case Bool:
		return excel.Boolean(v.Bool)
	case Error:
		return excel.Err(v.Str)
	}
	return excel.Num(0) // a blank a formula gives shows as 0
}

// readExcel reads the recorded answers and the book they are of.
func readExcel(t testing.TB) (*excelBook, []*excel.Answers) {
	t.Helper()
	data, err := excel.ReadData(filepath.Join(excelDir, "cases", "data.txt"))
	if err != nil {
		t.Fatal(err)
	}
	b := &excelBook{data: data, at: map[string]*excel.Case{}, last: map[string]int{}, size: map[string][2]int{}}
	for _, d := range append([]*excel.Data{data}, data.More...) {
		rows, cols, _ := data.Extent(d.Sheet)
		b.size[strings.ToUpper(d.Sheet)] = [2]int{rows, cols}
	}
	files, _ := filepath.Glob(filepath.Join(excelDir, "*.txt"))
	var all []*excel.Answers
	for _, f := range files {
		family := strings.TrimSuffix(filepath.Base(f), ".txt")
		if family == "known" {
			continue
		}
		text, err := os.ReadFile(f)
		if err != nil {
			t.Fatal(err)
		}
		a, err := excel.ParseAnswers(family, text)
		if err != nil {
			t.Fatal(err)
		}
		for i := range a.Cases {
			c := &a.Cases[i]
			b.at[family+"!"+c.Cell] = c
			r, _, _ := grid.ParseCell(c.Cell)
			b.last[family] = max(b.last[family], r)
		}
		all = append(all, a)
	}
	if len(all) == 0 {
		t.Fatal("no recorded answers")
	}
	return b, all
}

// computed is what the engine gives a case: its result, or why it is unknown.
func computed(e *Engine, c *excel.Case) (g excel.Grid, unknown string) {
	defer func() {
		if r := recover(); r != nil {
			g, unknown = excel.One(excel.Str(fmt.Sprint("the engine fails: ", r))), ""
		}
	}()
	r, col, _ := grid.ParseCell(c.Cell)
	v := e.Compute(c.Family, r, col)
	if v.Kind == Error && v.Str == ErrUnsupported {
		return nil, v.Why()
	}
	a, ok := e.ArrayOf(c.Family, r, col)
	if !c.Dynamic || !ok {
		return excel.One(toExcel(v)), ""
	}
	if r+a.Rows-1 > maxRows || col+a.Cols-1 > grid.MaxCols {
		return excel.One(excel.Err("#SPILL!")), "" // as sheets stores it
	}
	for i := range a.Rows {
		var line []excel.Value
		for j := range a.Cols {
			x := a.At(i, j)
			if x.Kind == Error && x.Str == ErrUnsupported {
				return nil, x.Why()
			}
			if x.Kind == Array || x.Kind == Ref {
				return nil, "an array inside the array" // sheets stores no such result
			}
			line = append(line, toExcel(finalScalar(x)))
		}
		g = append(g, line)
	}
	return g, ""
}

// wrongToday is a line of known.txt: a case the engine gets wrong today, its
// finding in docs/excel-findings.md, and what the engine gives.
type wrongToday struct {
	finding string
	gives   excel.Grid
}

// knownWrong reads known.txt, by the case's formula.
func knownWrong(t testing.TB) map[string]wrongToday {
	t.Helper()
	b, err := os.ReadFile(filepath.Join(excelDir, "known.txt"))
	if err != nil {
		t.Fatal(err)
	}
	out := map[string]wrongToday{}
	for i, line := range strings.Split(string(b), "\n") {
		if line == "" || strings.HasPrefix(line, "#") {
			continue
		}
		f := strings.Split(line, "\t")
		if len(f) != 3 || f[0] == "" {
			t.Fatalf("known.txt:%d: want a finding, a formula and what sheets gives, tabs between: %s", i+1, line)
		}
		gives, err := excel.ParseGrid(f[2])
		if err != nil {
			t.Fatalf("known.txt:%d: %v", i+1, err)
		}
		if _, twice := out[f[1]]; twice {
			t.Fatalf("known.txt:%d: %s twice", i+1, f[1])
		}
		out[f[1]] = wrongToday{f[0], gives}
	}
	return out
}

// TestExcelRecorded holds the engine to every recorded answer. Unknown is
// never wrong; a difference known.txt does not list is; so is a listed one
// whose wrong result is now another; and so is a line of known.txt the engine
// now gets right, which its fix takes out.
//
// ORACLE_KNOWN=<file> writes known.txt as it should be now there; a new
// difference comes last, its finding "?".
func TestExcelRecorded(t *testing.T) {
	t.Parallel()
	b, all := readExcel(t)
	known := knownWrong(t)
	e := New(b)
	agree, unknown, wrong := 0, 0, 0
	unknownBy, usedBy := map[string]int{}, map[string]int{}
	found := map[string]string{} // what the engine gives, by formula
	for _, a := range all {
		for i := range a.Cases {
			c := &a.Cases[i]
			got, why := computed(e, c)
			fns := formula.CalledFunctions(c.Formula)
			for _, f := range fns {
				usedBy[f]++
			}
			k, listed := known[c.Text()]
			delete(known, c.Text())
			switch {
			case why != "":
				unknown++
				for _, f := range fns {
					unknownBy[f]++
				}
				if listed {
					t.Errorf("%s!%s %s is unknown now, not wrong: take its line (%s) out of known.txt", c.Family, c.Cell, c.Text(), k.finding)
				}
			case excel.CompareGrids(got, c.Want) == excel.Differs:
				wrong++
				found[c.Text()] = got.String()
				switch {
				case listed && excel.CompareGrids(got, k.gives) == excel.Differs:
					t.Errorf("%s!%s %s (%s): got %s, where known.txt says %s; Excel gives %s", c.Family, c.Cell, c.Text(), k.finding, got, k.gives, c.Want)
				case !listed:
					t.Errorf("%s!%s %s: got %s, Excel gives %s", c.Family, c.Cell, c.Text(), got, c.Want)
				}
			default:
				agree++
				if listed {
					t.Errorf("%s!%s %s agrees with Excel now: take its line (%s) out of known.txt", c.Family, c.Cell, c.Text(), k.finding)
				}
			}
		}
	}
	for text, k := range known {
		t.Errorf("known.txt lists %s (%s), which is no recorded case", text, k.finding)
	}
	names := make([]string, 0, len(unknownBy))
	for f := range unknownBy {
		names = append(names, f)
	}
	sort.Strings(names)
	stdslices.SortStableFunc(names, func(a, b string) int { return unknownBy[b] - unknownBy[a] })
	for i, f := range names {
		names[i] = fmt.Sprintf("%s %d/%d", f, unknownBy[f], usedBy[f])
	}
	t.Logf("%d cases: %d agree, %d unknown, %d wrong (known.txt)", agree+unknown+wrong, agree, unknown, wrong)
	t.Logf("unknown, by function (of the cases calling it): %s", strings.Join(names, ", "))
	if out := os.Getenv("ORACLE_KNOWN"); out != "" {
		writeKnown(t, out, found)
	}
}

// writeKnown writes known.txt with the engine's results of now.
func writeKnown(t *testing.T, file string, found map[string]string) {
	b, err := os.ReadFile(filepath.Join(excelDir, "known.txt"))
	if err != nil {
		t.Fatal(err)
	}
	var out []string
	for _, line := range strings.Split(strings.TrimSpace(string(b)), "\n") {
		if line != "" && line[0] != '#' {
			f := strings.Split(line, "\t")
			got, ok := found[f[1]]
			if !ok {
				continue
			}
			line = f[0] + "\t" + f[1] + "\t" + got
			delete(found, f[1])
		}
		out = append(out, line)
	}
	var more []string
	for text, got := range found {
		more = append(more, "?\t"+text+"\t"+got)
	}
	sort.Strings(more)
	if err := os.WriteFile(file, []byte(strings.Join(append(out, more...), "\n")+"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
}

// TestExcelCoversEveryFunction fails for a function the engine registers
// that the case lists call fewer than three times, and for lists that were
// changed since Excel was asked.
func TestExcelCoversEveryFunction(t *testing.T) {
	_, all := readExcel(t)
	uses := map[string]int{}
	var recorded []string
	for _, a := range all {
		for _, c := range a.Cases {
			recorded = append(recorded, c.Family+"!"+c.Cell+" "+c.Text())
			for _, f := range formula.CalledFunctions(c.Formula) {
				uses[f]++
			}
			for _, f := range []string{"_TRO_LEADING", "_TRO_TRAILING", "_TRO_ALL"} {
				if strings.Contains(formula.ToFile(c.Formula), f+"(") {
					uses[f]++
				}
			}
			if strings.Contains(c.Formula, "@") {
				uses["SINGLE"]++
			}
			if strings.Contains(c.Formula, "#") && strings.Contains(formula.ToFile(c.Formula), "ANCHORARRAY(") {
				uses["ANCHORARRAY"]++
			}
		}
	}
	for f := range fns {
		if uses[f] < 3 {
			t.Errorf("%s has %d cases: add some to %s/cases and record Excel's answers (docs/excel-oracle.md)", f, uses[f], excelDir)
		}
	}
	cases, err := excel.ReadCases(filepath.Join(excelDir, "cases"))
	if err != nil {
		t.Fatal(err)
	}
	var listed []string
	for _, c := range cases {
		listed = append(listed, c.Family+"!"+c.Cell+" "+c.Text())
	}
	sort.Strings(listed)
	sort.Strings(recorded)
	if !stdslices.Equal(listed, recorded) {
		t.Errorf("the case lists and the recorded answers differ: record Excel's answers again (docs/excel-oracle.md)")
	}
}

// TestExcelNoticesAChange shows that the recorded answers do hold the
// engine: one function that gives another result is noticed.
func TestExcelNoticesAChange(t *testing.T) {
	b, all := readExcel(t)
	was := *fns["ROUND"]
	defer func() { *fns["ROUND"] = was }()
	fns["ROUND"].f = func(c *ctx, a []Value) Value {
		v := was.f(c, a)
		if v.Kind == Number {
			v.Num++
		}
		return v
	}
	e, noticed := New(b), 0
	for _, a := range all {
		for i := range a.Cases {
			if c := &a.Cases[i]; strings.HasPrefix(c.Formula, "ROUND(") {
				if got, why := computed(e, c); why == "" && excel.CompareGrids(got, c.Want) == excel.Differs {
					noticed++
				}
			}
		}
	}
	if noticed < 5 {
		t.Errorf("ROUND giving one too many was noticed by %d cases only", noticed)
	}
}

// TestExcelFindingsAreExplained: every difference listed as known, of the
// engine and of the edits, is a finding the page explains.
func TestExcelFindingsAreExplained(t *testing.T) {
	page, err := os.ReadFile("../../docs/excel-findings.md")
	if err != nil {
		t.Fatal(err)
	}
	for _, list := range []string{"testdata/excel/known.txt", "../cli/testdata/excel-edits/known.txt"} {
		b, err := os.ReadFile(list)
		if err != nil {
			t.Fatal(err)
		}
		n := 0
		for _, l := range strings.Split(string(b), "\n") {
			if l == "" || l[0] == '#' {
				continue
			}
			n++
			if id := strings.Fields(l)[0]; !strings.Contains(string(page), "**"+id+"**") {
				t.Errorf("%s: %s is not in docs/excel-findings.md", list, id)
			}
		}
		t.Logf("%s: %d lines", list, n)
	}
}

// A plain formula that ReadsOneOf says reads its ranges whole gives what it
// gives as a dynamic array: lint finds all that a program meant otherwise.
func TestReadsOneOfFindsAll(t *testing.T) {
	t.Parallel()
	b, all := readExcel(t)
	// What the text does not say: how large INDIRECT or INDEX at a computed
	// place is. TYPE tells an array from a cell whatever is read.
	untold := func(text string) bool {
		return strings.Contains(text, "TYPE(") || strings.HasPrefix(text, "INDIRECT(") || strings.Contains(text, "#,") ||
			strings.Contains(text, "INDEX(") || strings.Contains(text, "#)") ||
			text == "SUMPRODUCT(MAX(LARGE(D!A1:A3*1,1)))" // the array LARGE takes, for one of it
	}
	alike, apart := 0, 0
	for _, a := range all {
		for i := range a.Cases {
			text := formula.FromFile(formula.ToFile(a.Cases[i].Formula))
			reads := ReadsOneOf(text, func(name string) (string, bool) { return b.Name(name, "") })
			plain, array := New(b).Eval("T", 5, 30, text), New(oneArray{b}).Eval("T", 5, 30, text)
			if unknownValue(plain) || unknownValue(array) || strings.Contains(text, "{") || untold(text) {
				continue
			}
			if same := sameValue(plain, array); same && reads {
				alike++
			} else if !same && !reads {
				if apart++; apart <= 60 {
					t.Errorf("=%s: %s plain, %s as an array, and not found", text, inWords(plain), inWords(array))
				}
			}
		}
	}
	t.Logf("%d found that give the same either way", alike)
}

// oneArray has the formula computed as a dynamic array.
type oneArray struct{ *excelBook }

func (b oneArray) ArrayAt(sheet string, row, col int) (int, int, Area, bool) {
	return row, col, Area{row, col, row, col}, sheet == "T"
}
