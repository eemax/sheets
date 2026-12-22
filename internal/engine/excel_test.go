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

// excelBook is the workbook of the cases: the sheet D, and a sheet of
// formulas per family.
type excelBook struct {
	data *excel.Data
	at   map[string]*excel.Case // by "family!B2"
	last map[string]int
}

func (b *excelBook) Cell(sheet string, row, col int) (Value, string) {
	if strings.EqualFold(sheet, "D") {
		return fromExcel(b.data.Cells[[2]int{row, col}]), ""
	}
	if c := b.at[sheet+"!"+grid.CellName(row, col)]; c != nil {
		kind := excel.Plain
		if c.Dynamic {
			kind = excel.Dynamic
		}
		text := excel.Unfold(c.Formula, kind)
		if t, ok := formula.InlineLet(text); ok && strings.Contains(strings.ToUpper(text), "LET(") {
			text = t // as sheets gives the engine LET
		}
		return Value{}, formula.FromFile(formula.ToFile(text))
	}
	return Value{}, ""
}

func (b *excelBook) Extent(sheet string) (int, int, bool) {
	if strings.EqualFold(sheet, "D") {
		rows, cols := 0, 0
		for at := range b.data.Cells {
			rows, cols = max(rows, at[0]), max(cols, at[1])
		}
		return rows, cols, true
	}
	n, ok := b.last[sheet]
	return n, 2, ok
}

func (b *excelBook) Name(name, _ string) (string, bool) {
	for _, n := range b.data.Names {
		if strings.EqualFold(n.Name, name) {
			return n.Ref, true
		}
	}
	return "", false
}

func (b *excelBook) ArrayAt(sheet string, row, col int) (int, int, Area, bool) {
	for r := row; r > 0 && r > row-12; r-- { // the cases stand in column B, 12 rows apart when they spill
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
	b := &excelBook{data: data, at: map[string]*excel.Case{}, last: map[string]int{}}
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

// knownWrong reads known.txt: the cases the engine gets wrong today, each
// with its finding in docs/excel-findings.md.
func knownWrong(t testing.TB) map[string]string {
	t.Helper()
	b, err := os.ReadFile(filepath.Join(excelDir, "known.txt"))
	if err != nil {
		t.Fatal(err)
	}
	out := map[string]string{}
	for i, line := range strings.Split(string(b), "\n") {
		if line == "" || strings.HasPrefix(line, "#") {
			continue
		}
		finding, text, ok := strings.Cut(line, "\t")
		if !ok || finding == "" {
			t.Fatalf("known.txt:%d: want a finding, a tab and a formula: %s", i+1, line)
		}
		if out[text] != "" {
			t.Fatalf("known.txt:%d: %s twice", i+1, text)
		}
		out[text] = finding
	}
	return out
}

// TestExcelRecorded holds the engine to every recorded answer. Unknown is
// never wrong; a difference known.txt does not list is; and so is a line of
// known.txt the engine now gets right, which its fix takes out.
//
// ORACLE_KNOWN=<file> writes the differences there, for known.txt.
func TestExcelRecorded(t *testing.T) {
	b, all := readExcel(t)
	known := knownWrong(t)
	e := New(b)
	agree, unknown, wrong := 0, 0, 0
	unknownBy, usedBy := map[string]int{}, map[string]int{}
	var found []string
	for _, a := range all {
		for i := range a.Cases {
			c := &a.Cases[i]
			got, why := computed(e, c)
			fns := formula.CalledFunctions(c.Formula)
			for _, f := range fns {
				usedBy[f]++
			}
			finding, listed := known[c.Text()]
			delete(known, c.Text())
			switch {
			case why != "":
				unknown++
				for _, f := range fns {
					unknownBy[f]++
				}
				if listed {
					t.Errorf("%s!%s %s is unknown now, not wrong: take its line (%s) out of known.txt", c.Family, c.Cell, c.Text(), finding)
				}
			case excel.CompareGrids(got, c.Want) == excel.Differs:
				wrong++
				found = append(found, fmt.Sprintf("?\t%s\t%s\t%s\t%s\t%v", c.Text(), c.Want, got, c.Web, c.Family+"!"+c.Cell))
				if !listed {
					t.Errorf("%s!%s %s: got %s, Excel gives %s", c.Family, c.Cell, c.Text(), got, c.Want)
				}
			default:
				agree++
				if listed {
					t.Errorf("%s!%s %s agrees with Excel now: take its line (%s) out of known.txt", c.Family, c.Cell, c.Text(), finding)
				}
			}
		}
	}
	for text, finding := range known {
		t.Errorf("known.txt lists %s (%s), which is no recorded case", text, finding)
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
		if err := os.WriteFile(out, []byte(strings.Join(found, "\n")+"\n"), 0o644); err != nil {
			t.Fatal(err)
		}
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
