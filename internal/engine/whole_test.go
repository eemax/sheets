package engine

import (
	"fmt"
	"math"
	"math/rand/v2"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

// longBook is a book whose sheets hold a cell in their last row, as far as the
// engine can tell: it computes whole columns row by row, to the end.
type longBook struct{ *mapBook }

func (b longBook) Extent(sheet string) (int, int, bool) {
	_, cols, ok := b.mapBook.Extent(sheet)
	return maxRows, cols, ok
}

// wholeFormulas makes formulas over whole columns, of every function the
// engine has.
type wholeFormulas struct{ *rand.Rand }

func (g wholeFormulas) of(xs ...string) string { return xs[g.IntN(len(xs))] }

func (g wholeFormulas) column() string {
	return g.of("A:A", "B:B", "A:A", "C:C", "A:B", "Data!A:A", "Data!B:B", "A2:A100", "A1:A99", "B2:B100", "B1:B6", "A3:A100")
}

// array is an argument taken whole.
func (g wholeFormulas) array(deep int) string {
	if deep <= 0 || g.IntN(3) == 0 {
		return g.of(g.column(), g.column(), "ROW(A:A)", "ROW(B2:B100)")
	}
	x := func() string { return g.array(deep - 1) }
	switch g.IntN(19) {
	case 0, 1, 2:
		return x() + g.of("+", "-", "*", "/", "=", "<>", "<", ">=", "&") + g.of(g.one(), x())
	case 3:
		return "(" + x() + g.of("=", ">", "<=") + g.one() + ")*" + x()
	case 4:
		return "IF(" + x() + g.of("=", ">") + g.one() + "," + g.of(x(), g.one()) + g.of("", ","+x(), ","+g.one()) + ")"
	case 5:
		return "IFERROR(" + x() + "," + g.of(x(), g.one()) + ")"
	case 6:
		return g.of("MOD", "ROUND", "POWER") + "(" + x() + "," + g.of("2", "3", x()) + ")"
	case 7:
		return g.of("ABS", "LEN", "ISBLANK", "ISNUMBER", "ISERROR", "N", "T", "-", "--", "INT", "SIGN") + "(" + x() + ")"
	case 8:
		return g.of("SORT", "UNIQUE", "TRANSPOSE", "TOCOL") + "(" + x() + g.of("", "", ",1") + ")"
	case 9:
		return "FILTER(" + x() + "," + x() + g.of("=", ">", "<>") + g.one() + g.of("", ",0") + ")"
	case 10:
		return g.of("TAKE", "DROP") + "(" + x() + "," + g.of("3", "-3", "1", "99") + ")"
	case 11:
		return g.of("HSTACK", "VSTACK", "SORTBY") + "(" + x() + "," + x() + ")"
	case 12:
		return "INDEX(" + x() + "," + g.of("0", "2", "50", "100") + g.of("", ",1") + ")"
	case 13:
		return "SUBTOTAL(" + g.of("9", "2", "3", "4") + ",OFFSET(B1,ROW(" + g.of("B:B", "B1:B6") + ")-1,0))"
	case 14:
		return g.of("COUNTIF", "SUMIF") + "(" + g.column() + "," + g.of(x(), g.one()) + ")"
	case 15:
		return g.of("MAP("+x()+",LAMBDA(v,"+g.of("v*2", "v&\"\"", "ISBLANK(v)", "IF(v>1,v,0)")+"))", "SCAN("+g.one()+","+x()+",LAMBDA(a,v,"+g.of("N(a)+N(v)", "a&v")+"))",
			"BYROW("+x()+","+g.of("SUM", "COUNTA", "LAMBDA(r,MAX(r))")+")", "BYCOL("+x()+","+g.of("SUM", "COUNT", "LAMBDA(c,ROWS(c))")+")")
	case 16:
		return g.of("TRIMRANGE("+g.column()+g.of("", ",1", ",2", ",0,3")+")", g.of("A1:.A100", "B1.:.B100", "A.:.B", "C:.C", "B3.:B100"), "REGEXREPLACE("+x()+",\"[01]\",\"y\")", "REGEXTEST("+x()+",\"^$|2\")")
	case 17:
		return g.of("GROUPBY("+x()+","+x()+","+g.of("SUM", "COUNTA", "MAX", "LAMBDA(v,ROWS(v))")+g.of("", ",0", ",,0", ",,,-1")+")", "PIVOTBY("+g.column()+","+g.column()+","+x()+","+g.of("SUM", "COUNT")+")")
	}
	return "XLOOKUP(" + g.of(x(), g.one()) + "," + g.column() + "," + g.column() + ",0)"
}

// call is a function of arguments, some of which its name may have already.
func call(name, args string) string {
	if !strings.Contains(name, "(") {
		name += "("
	}
	return name + args + ")"
}

func (g wholeFormulas) one() string { return g.of("0", "1", "2", "5", `""`, `"x"`, "D1", "0.5", "3") }

func (g wholeFormulas) formula() string {
	x := func() string { return g.array(g.IntN(3)) }
	switch g.IntN(13) {
	case 11:
		return g.of("REDUCE("+g.one()+","+x()+",LAMBDA(a,v,"+g.of("N(a)+N(v)", "a+1", "IF(v>a,v,a)")+"))", "PERCENTOF("+x()+","+x()+")", "SUM(TREND("+g.column()+","+g.column()+"))", "INDEX(LINEST("+g.column()+"),1)")
	case 0, 1, 2:
		return "SUM(" + x() + ")"
	case 3, 4:
		return "SUMPRODUCT(" + x() + g.of("", ","+x()) + ")"
	case 5:
		return call(g.of("ROWS", "COLUMNS", "COUNTBLANK", "TYPE", "IRR", "XOR", "CONCAT", "SINGLE", "TEXTJOIN(\",\",TRUE,", "TEXTJOIN(\",\",FALSE,"), x())
	case 6, 7:
		return g.of("COUNT", "COUNTA", "AVERAGE", "AVERAGEA", "MAX", "MIN", "MAXA", "MINA", "AND", "OR", "MEDIAN", "MODE", "PRODUCT", "SUMSQ", "STDEV", "STDEV.P",
			"VAR", "AVEDEV", "DEVSQ", "GEOMEAN", "HARMEAN", "GCD", "LCM", "STDEVA", "VARPA", "MULTINOMIAL") + "(" + x() + g.of("", "", ",1") + ")"
	case 8:
		return g.of("LARGE", "SMALL", "PERCENTILE", "QUARTILE", "TRIMMEAN") + "(" + x() + "," + g.of("1", "2", "0.5", "7") + ")"
	case 9:
		return call(g.of("SLOPE", "INTERCEPT", "CORREL", "RSQ", "COVAR", "SUMXMY2", "SUMX2PY2", "MMULT", "FREQUENCY", "XNPV(0.1,", "COVARIANCE.S", "FORECAST(1,"), x()+","+x())
	case 10:
		return g.of("MATCH", "XMATCH") + "(" + g.one() + "," + x() + "," + g.of("0", "1", "-1") + ")"
	}
	return g.of("LOOKUP("+g.one()+","+x()+","+x()+")", "LOOKUP("+g.one()+","+x()+")", "VLOOKUP("+g.one()+","+x()+",1,"+g.of("0", "1")+")",
		"XLOOKUP("+g.one()+","+x()+","+x()+","+g.of("0", "D1", "")+","+g.of("0", "-1", "1")+","+g.of("1", "-1")+")",
		"AGGREGATE("+g.of("14", "15", "16")+",6,"+x()+","+g.of("1", "3")+")", "SUMIFS(B:B,"+g.column()+","+g.one()+")", "COUNTIFS(A:A,"+g.one()+","+g.column()+","+x()+")")
}

// What is made of a whole column's tail is what computing every row gives, or
// unknown: on sheets of a hundred rows both can be had. Formulas are made at
// random over all the functions.
func TestWholeColumnsAsRowByRow(t *testing.T) {
	defer func(n int) { maxRows = n }(maxRows)
	maxRows = 100
	b := newBook(map[string]any{"A1": 1, "A2": 2, "A4": 1, "A5": 5, "A6": 3, "B1": 10, "B2": 20, "B3": 30, "B4": 40, "B5": 50, "B6": 60,
		"C1": "x", "C2": true, "C3": "", "C5": 2, "D1": 4, "E15": 1})
	n := 60000
	if testing.Short() {
		n = 6000
	}
	known, unknown, bad := 0, map[string]int{}, 0
	for i := range n {
		g := wholeFormulas{rand.New(rand.NewPCG(1, uint64(i)))}
		text := formula.FromFile(formula.ToFile(g.formula()))
		for _, array := range []bool{true, false} {
			b.arrays = map[string]Area{}
			if array {
				b.arrays["Sheet1!G20"] = Area{20, 7, 20, 7}
			}
			short := New(b).Eval("Sheet1", 20, 7, text)
			if unknownValue(short) {
				unknown[short.Why()]++
				continue
			}
			long := New(longBook{b}).Eval("Sheet1", 20, 7, text)
			known++
			same := sameValue(short, long) || short.Kind == Number && long.Kind == Number && math.Abs(short.Num-long.Num) <= 1e-9*math.Max(1, math.Abs(long.Num))
			if !same && !unknownValue(long) {
				if bad++; bad <= 40 {
					t.Errorf("seed %d: =%s (array %v): %s, and row by row %s", i, text, array, inWords(short), inWords(long))
				}
			}
		}
	}
	t.Logf("%d as row by row, unknown: %v", known, unknown)
	if known < n/2 {
		t.Errorf("only %d of %d known", known, 2*n)
	}
}

func inWords(v Value) string {
	switch v.Kind {
	case Number:
		return fmt.Sprint(v.Num)
	case Bool:
		return fmt.Sprint(v.Bool)
	case Error:
		return v.Str + " " + v.Why()
	}
	return fmt.Sprintf("%q", v.Str)
}
