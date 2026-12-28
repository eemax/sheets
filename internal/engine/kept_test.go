package engine

import (
	"fmt"
	"math/rand"
	"os"
	"regexp"
	"strconv"
	"strings"
	"testing"
	"time"
)

// keptBook is a sheet of made-up cells.
type keptBook struct {
	cells      map[[2]int]Value
	formulas   map[[2]int]string
	forgotten  map[[2]int]bool // cells of Data that are formulas since
	rows, cols int
	array      bool // the formulas looked at are array formulas
}

func (b *keptBook) ArrayAt(_ string, row, col int) (int, int, Area, bool) {
	return row, col, Area{row, col, row, col}, b.array && col == b.cols
}

func (b *keptBook) Cell(sheet string, row, col int) (Value, string) {
	if b.forgotten[[2]int{row, col}] && !strings.EqualFold(sheet, "Other") {
		return Value{}, "1"
	}
	return b.cells[[2]int{row, col}], b.formulas[[2]int{row, col}]
}
func (b *keptBook) Extent(sheet string) (int, int, bool) {
	return b.rows, b.cols, strings.EqualFold(sheet, "Data") || strings.EqualFold(sheet, "Other") // which holds the same
}

// Name gives names for columns: rows_B_2_40 is Data!$B$2:$B$40.
func (b *keptBook) Name(name, _ string) (string, bool) {
	p := strings.Split(strings.ToUpper(name), "_")
	if len(p) != 4 || p[0] != "ROWS" {
		return "", false
	}
	return fmt.Sprintf("Data!$%s$%s:$%s$%s", p[1], p[2], p[1], p[3]), true
}

// oddTexts are texts that read, fold or sort in a way of their own.
var oddTexts = strings.Split("a|A|b|abc|ABC|abcd|a*|a~*|~|*|?|a?c|ß|ss|SS|ẞ|ς|σ|Σ|İ|i|ı|I|é|e|É|æ|ae|co-op|coop|co op|x-1|x-2|"+
	"1|01|1.0|1.10|2.3|2,3|1 200|1,200|1e3|1000|10%|0.1|$5|5 kr|(3)|1/2/2024|2/1/2024|2024-01-02|45293|Jan 2|2 Jan 2024|1-2|10-20|12:30|0.5|13.30|March|mars 5|"+
	"TRUE|true|FALSE|#N/A|#n/a|<5|=5|>5|<>|=||\u00a0|²|2|１|x\u200bx|xx|q'r|qr|"+strings.Repeat("k", 255)+"|"+strings.Repeat("k", 256)+"|"+strings.Repeat("K", 300), "|")

func oddValue(r *rand.Rand, kind int) Value {
	switch kind {
	case 0: // few whole numbers, as people have them
		return num(float64(r.Intn(12)))
	case 1:
		return str(oddTexts[r.Intn(len(oddTexts))])
	case 2:
		return num([]float64{0.1 + 0.2, 0.3, 0.30000000000000001, -0.0, 0, 1, 1000, 1200, 2.3, 45293, 43831, 0.5, 0.1, 1e15, 1e15 + 1, 1e-320, 5, 1.1, -3, 1462, 60, 61, 9e59, -8e59}[r.Intn(24)])
	case 3:
		return boolean(r.Intn(2) == 0)
	case 4:
		return errv([]string{ErrNA, ErrDiv0, ErrRef, ErrValue}[r.Intn(4)])
	case 5:
		return str("key " + strconv.Itoa(r.Intn(20)))
	case 6:
		return str("KEY " + strconv.Itoa(r.Intn(20)))
	}
	return Value{}
}

func madeBook(r *rand.Rand) *keptBook {
	b := &keptBook{cells: map[[2]int]Value{}, formulas: map[[2]int]string{}, rows: 40 + r.Intn(60), cols: 8}
	for c := 1; c <= 6; c++ {
		// What a column holds: mostly one or two kinds of thing.
		kinds := [][]int{{0}, {5}, {0, 7}, {5, 6}, {1}, {1, 2}, {2}, {0, 1, 2, 3, 4, 5, 6, 7}, {5, 7, 4}, {0, 5}}[r.Intn(10)]
		sorted := r.Intn(4) == 0
		for row := 1; row <= b.rows; row++ {
			at := [2]int{row, c}
			if b.cells[at] = oddValue(r, kinds[r.Intn(len(kinds))]); sorted {
				b.cells[at] = num(float64(row / 2))
			}
			switch n := r.Intn(400); {
			case n < 40 && c > 1: // its value by a formula, and what the file kept of it none
				b.formulas[at], b.cells[at] = fmt.Sprintf("%c%d", 'A'+c-2, row), Value{}
			case n == 40:
				b.formulas[at], b.cells[at] = `CUBEVALUE("x","y")`, Value{}
			case n == 41:
				b.formulas[at], b.cells[at] = fmt.Sprintf("%c%d+1", 'A'+c-1, row), Value{} // itself
			}
		}
	}
	return b
}

// madeFormula is a formula of row at that looks through columns.
func madeFormula(r *rand.Rand, b *keptBook, at int, form string) string {
	col := func() string { return string(rune('A' + r.Intn(6))) }
	c1, r1 := col(), 1+r.Intn(3)
	r2 := b.rows - r.Intn(3)
	span := func(c string) string {
		switch form[0] {
		case 'g': // growing
			return fmt.Sprintf("%s$1:%s%d", c, c, max(at, 1))
		case 's': // shrinking
			return fmt.Sprintf("%s%d:%s$%d", c, at, c, b.rows)
		case 'w':
			return c + ":" + c
		}
		switch r.Intn(12) {
		case 0:
			return fmt.Sprintf("Other!$%s$%d:$%s$%d", c, r1, c, r2)
		case 1:
			return fmt.Sprintf("rows_%s_%d_%d", c, r1, r2)
		}
		return fmt.Sprintf("$%s$%d:$%s$%d", c, r1, c, r2)
	}
	x := fmt.Sprintf("$%s%d", col(), at)
	if r.Intn(3) == 0 {
		x = fmt.Sprintf("$%s%d", c1, at)
	}
	switch r.Intn(12) {
	case 0:
		x = strconv.Quote(strings.ReplaceAll(oddTexts[r.Intn(len(oddTexts))], `"`, ""))
	case 1:
		x = x + `&"*"`
	case 2:
		x = `"*"&` + x + `&"?"`
	case 3:
		x = fmt.Sprintf(`"%s"&%s`, []string{">", "<", ">=", "<=", "<>", "="}[r.Intn(6)], x)
	}
	a, d, e := span(c1), span(col()), span(col())
	switch r.Intn(24) { // one cell or a value where a column is looked for
	case 0:
		d = fmt.Sprintf("$%s$%d", col(), r1)
	case 1:
		d = "5"
	case 2:
		e = fmt.Sprintf("Other!$%s$%d", col(), r1)
	case 3:
		x = fmt.Sprintf("Other!$%s$%d", col(), at)
	case 4:
		x = fmt.Sprintf("$%s$%d", c1, r1)
	}
	table := fmt.Sprintf("$A$%d:$F$%d", r1, r2)
	forms := []string{
		"MATCH(X,A,0)", "MATCH(X,A,0)", "MATCH(X,A,1)", "MATCH(X,A,-1)", "VLOOKUP(X,T,3,FALSE)", "VLOOKUP(X,T,2,TRUE)", "VLOOKUP(X,T,9,0)",
		"HLOOKUP(X,T,3,FALSE)", "XLOOKUP(X,A,D)", `XLOOKUP(X,A,D,"none",0,-1)`, "XMATCH(X,A)", "XMATCH(X,A,0,-1)", "XMATCH(X,A,2)", "XMATCH(X,A,-1)", "XMATCH(X,A,1,-1)",
		"XLOOKUP(X,A,D,,1)", "INDEX(D,MATCH(X,A,0))", "LOOKUP(X,A,D)", "LOOKUP(X,T)", "LOOKUP(X,A)", "LOOKUP(X,B:F)",
		"COUNTIF(A,X)", `COUNTIF(A,">="&X)`, "COUNTIFS(A,X,D,Y)", "COUNTIFS(A,Y,D,X,E,Y)", "SUMIF(A,X,D)", "SUMIF(A,X)", "SUMIFS(D,A,X)", "SUMIFS(D,A,X,E,Y)",
		"AVERAGEIF(A,X,D)", "AVERAGEIFS(D,A,X)", "MINIFS(D,A,X)", "MAXIFS(D,A,X,E,Y)", "COUNTIF(T,X)", "SUMIF(T,X)",
		"SUM(A)", "AVERAGE(A)", "MIN(A)", "MAX(A)", "COUNT(A)", "COUNTA(A)", "SUM(T)", "MEDIAN(A)", "MODE(A)", "STDEV(A)", "COUNTBLANK(A)", "SUM(A,D)", "SUBTOTAL(9,A)",
		"RANK(X,A)", "RANK(X,A,1)", "RANK.AVG(X,A)", "LARGE(A,3)", "SMALL(A,ROW())", "PERCENTILE(A,0.3)", "QUARTILE.EXC(A,1)", "SUMPRODUCT((A=X)*1)", "SUMPRODUCT(--(A=X),D)", "SUMPRODUCT((A=X)*(D=Y)*E)",
		"SUMPRODUCT((A=X)*(D>Y))", "SUMPRODUCT((A=X)*(D=Y))", "SUMPRODUCT(--(A=X))", "SUMPRODUCT(--(D<>X),--(A=Y),E)", "SUMPRODUCT((X=A)*D)", "SUMPRODUCT((A=\"\")*(D<Y)*2)", "COUNTIF(A,\">\"&Y)", "COUNTIFS(A,X,D,\"<=\"&Y)", "COUNTIFS(A,X,D,\">\"&Y)+1", "COUNTIFS(D,\">=\"&Y,D,\"<\"&Y+3)", "COUNTIFS(A,X,D,\">=\"&Y,D,\"<\"&Y+3)", "COUNTIFS(D,\">\"&Y,A,X)", "SUMIFS(D,A,\">\"&Y)", "SUMPRODUCT((A=X)/COUNTIF(A,A))", "SUM(COUNTIF(A,{1,2,\"a\"}))", "CONCAT(A)", "FREQUENCY(A,D)", "SUMPRODUCT(A,D)",
		"MAX(IF(A=X,D))", "MIN(IF(A=X,IF(D=Y,E)))", "SUM(IF(A=X,D,\"\"))", "AVERAGE(IF((A=X)*(D=Y),E))", "COUNT(IF(A=X,D))", "MEDIAN(IF(A=X,D*2-1))", "LARGE(IF(A=X,D),2)", "SMALL(IF(A=X,ROW(A)-ROW(A)+D),1)", "STDEV(IF(A=X,D))", "PRODUCT(IF(A=X,D,\"x\"))",
		"SMALL(IF(A=X,ROW(A)),2)", "PERCENTILE(IF(A=X,D),0.5)", "MAX(IF(A=X,5))", "MAX(IF(A=X,Y))", "MIN(IF(A=X,D,0))",
		`TEXTJOIN(",",TRUE,IF(A=X,D,""))`, `CONCAT(IF(A=X,D,""))`, `TEXTJOIN(",",TRUE,IF(A=X,D))`, `TEXTJOIN("-",FALSE,IF(A=X,D,""))`,
		"FILTER(D,A=X)", `FILTER(D,(A=X)*(D=Y),"none")`, "SUM(FILTER(D,A=X))", "ROWS(FILTER(T,A=X))", "ROWS(UNIQUE(FILTER(D,A=X,0)))", `TEXTJOIN("|",TRUE,FILTER(D,A=X))`,
		"LOOKUP(2,1/(A=X),D)", "LOOKUP(2,1/((A=X)*(D=Y)),E)", "LOOKUP(2,1/(A=X)/(D<>Y),E)", "LOOKUP(9,1/(A=X),D&\"\")", "LOOKUP(1,1/(A=X),D)", "LOOKUP(2,1/(A=X)/2,D)",
		"MATCH(1,(A=X)*(D=Y),0)", "MATCH(TRUE,A=X,0)", "XMATCH(1,(A=X)*(D=Y),0,-1)", "XLOOKUP(1,(A=X)*(D=Y),E)", `XLOOKUP(1,(A=X)*(D=Y),E,"none",0,-1)`, "XLOOKUP(TRUE,A=X,T)", "INDEX(E,MATCH(1,(A=X)*(D=Y),0))", "MATCH(1,(A=X)*1)", "MATCH(2,(A=X)*2,0)",
		"AGGREGATE(14,6,D/(A=X),1)", "AGGREGATE(15,6,ROW(A)/(A=X)/(D=Y),2)", "AGGREGATE(15,6,D/((A=X)*(E=Y)),1)", "AGGREGATE(16,6,D/(A=X),0.5)", "AGGREGATE(14,4,D/(A=X),1)", "AGGREGATE(9,6,A)", "AGGREGATE(9,5,A)",
		"SUMPRODUCT((LEN(A)+D>X)*(MOD(D,7)=MOD(Y,7)))", "SUMPRODUCT((D+1>=X)*(D<>Y))", "SUM((D-X)^2/(D+Y))",
		"SUMPRODUCT(--(A>X))", "SUMPRODUCT(--(A<=Y))", "SUMPRODUCT((Y<A)*1)", "SUMPRODUCT(--(A>=D))",
		"MATCH(TRIM(X)&Y,TRIM(A)&D,0)", "MATCH(UPPER(X&Y),UPPER(A&D),0)", "XMATCH(X&Y,LOWER(CLEAN(A))&PROPER(D),0,-1)", `MATCH(X,SUBSTITUTE(LEFT(A,4)," ","")&RIGHT(D,2),0)`,
		"XLOOKUP(X&Y,A&D,E)", "MATCH(X&Y,A&D,0)", "INDEX(E,MATCH(X&\"-\"&Y,A&\"-\"&D,0))", "XMATCH(X,A&\"\")", "INDEX(SORTBY(A,D),ROW())", "INDEX(SORT(A),ROW())", "SUM(A*D)", "SUM(A*D)-X", "SUM(HSTACK(A,D))", "INDEX(CHOOSECOLS(T,2),ROW())", "SUMPRODUCT(1/COUNTIF(A,A))", "SUM(LEN(A))", "SUM(LEN(A))+LEN(X)", "MAX(LEN(A))",
		`COUNTIF(A,">"&Y*1.1)`, `COUNTIF(A,"="&Y/10)`, `COUNTIF(A,Y/10&"")`, `COUNTIF(A,"="&(Y&""))+COUNTIF(A,"="&Y)`, `SUMIF(A,"<>"&Y+0.3,D)`, `COUNTIFS(A,CONCATENATE("<=",Y/4),D,X)`, `MAXIFS(D,A,CONCAT(">=",Y*1.7))`, `LET(_xlpm.p,"<"&Y+1.09,SUMIF(A,_xlpm.p,D))`, `SUM(COUNTIF(A,"="&A))`,
		"SUBTOTAL(1,A)", "SUBTOTAL(4,A)", "SUBTOTAL(109,A)", "SUBTOTAL(3,A)", "SUBTOTAL(2,A)", "FORECAST(Y,A,D)", "TREND(A,D,Y)", "GROWTH(A,D,Y)", "INDEX(LINEST(A,D),1,2)", "SUM(LINEST(A,D,TRUE,TRUE))", "PERCENTOF(X,A)", "SUM(FREQUENCY(A,X))", "INDEX(FREQUENCY(A,D),2)", "SLOPE(A,D)",
		"ROWS(UNIQUE(A))", "SUM(A)/COUNT(A)+N(X)",
		"LOOKUP(2,1/(A=X),Y)", "LOOKUP(2,1/(A=X),5)", "LOOKUP(2,1/(A=X),ROW(A))", "LOOKUP(2,1/(A=X),D*2)", "LOOKUP(2,1/(A=X),Y+1)",
		"SUMPRODUCT(D*D*D*D*D*D*(A=X))", "SUMPRODUCT((A=X)*D*D*D*E*E*E)", "SUMPRODUCT(D,D,(A=X)*D*E*E*E)", "SUMPRODUCT((A=X)*D*D*D*D*D)", "MAX(IF((A=X)*D*D*D*E*E*E,D))",
		"SUM(INDEX(D,2):INDEX(D,9))+LEN(X)", "SUM(LEN(INDEX(D,2):INDEX(D,9)))",
		// Names of LET that are spelled as functions of Excel's, which files mark.
		"SUM(LEN(A))+LET(_xlpm.len,LAMBDA(_xlpm.x,9),SUM(_xlpm.len(A)))", "LET(_xlpm.sort,LAMBDA(_xlpm.x,9),SUM(_xlpm.sort(A)))+SUM(SORT(A))",
		"LET(_xlpm.if,LAMBDA(_xlpm.p,_xlpm.q,9),MAX(_xlpm.if(A=X,D)))", "LET(_xlpm.row,LAMBDA(_xlpm.p,9),AGGREGATE(14,6,_xlpm.row(D)/(A=X),1))", "LET(_xlpm.row,LAMBDA(_xlpm.p,9),MAX(IF(A=X,_xlpm.row(A))))",
		"LET(_xlpm.max,LAMBDA(_xlpm.p,9),_xlpm.max(IF(A=X,D)))", "LET(_xlpm.sumproduct,LAMBDA(_xlpm.p,9),_xlpm.sumproduct((A=X)*D))", "LET(_xlpm.filter,LAMBDA(_xlpm.p,_xlpm.q,9),_xlpm.filter(D,A=X))", "LET(_xlpm.countif,LAMBDA(_xlpm.p,_xlpm.q,9),_xlpm.countif(A,X))",
		"LET(_xlpm.p,A,COUNTIF(_xlpm.p,X))", "LET(_xlpm.p,A,SUM(IF(_xlpm.p=X,D)))", "LET(_xlpm.p,X,SUMPRODUCT((A=_xlpm.p)*D))", "LET(_xlpm.if,X,MAX(IF(A=_xlpm.if,D)))",
	}
	s := forms[r.Intn(len(forms))]
	if form == "whole" && strings.HasPrefix(s, "VLOOKUP(") {
		table = "$A:$F"
	}
	y := fmt.Sprintf("$%s%d", col(), at)
	return letters.ReplaceAllStringFunc(s, func(l string) string {
		return map[string]string{"X": x, "Y": y, "A": a, "D": d, "E": e, "T": table}[l]
	})
}

var letters = regexp.MustCompile(`\b[XYADET]\b`)

// TestKeptAsPlain holds what is kept of columns to reading each cell for each formula:
// the same results, the same words of why one is unknown. SEED=n ROUNDS=n for others.
func TestKeptAsPlain(t *testing.T) {
	defer func(n int) { fewRows = n }(fewRows)
	fewRows = 1
	seed, rounds := int64(1), 200
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	if s := os.Getenv("ROUNDS"); s != "" {
		rounds, _ = strconv.Atoi(s)
	}
	if testing.Short() {
		rounds /= 4
	}
	now := time.Date(2024, 5, 6, 0, 0, 0, 0, time.UTC)
	asked, unknown, wrong := 0, 0, 0
	for round := range rounds {
		r := rand.New(rand.NewSource(seed*1_000_003 + int64(round)))
		b := madeBook(r)
		quick, plain := New(b), New(b)
		plain.Plain = true
		for _, e := range []*Engine{quick, plain} {
			e.Now, e.Date1904 = func() time.Time { return now }, round%5 == 0
		}
		// As the judge does: what formulas read is there before they are worked out.
		for c := 1; c <= b.cols; c++ {
			for row := 1; row <= b.rows; row++ {
				quick.Compute("Data", row, c)
				plain.Compute("Data", row, c)
			}
		}
		for range 12 {
			// One formula, filled down.
			form := []string{"fixed", "fixed", "growing", "shrinking", "whole"}[r.Intn(5)]
			b.array = r.Intn(2) == 0
			pick := r.Int63()
			for at := 1; at <= b.rows; at++ {
				text := madeFormula(rand.New(rand.NewSource(pick)), b, at, form)
				v, w := quick.Eval("Data", at, 8, text), plain.Eval("data", at, 8, text)
				asked++
				if unknownValue(w) {
					unknown++
				}
				if v.Kind != w.Kind || v.Num != w.Num || v.Str != w.Str || v.Bool != w.Bool || v.Why() != w.Why() || arrayTold(quick, at) != arrayTold(plain, at) {
					if wrong++; wrong < 12 {
						t.Errorf("round %d (SEED=%d), row %d of %d: =%s\n kept:  %s\n plain: %s", round, seed, at, b.rows, short(text), told(v)+arrayTold(quick, at), told(w)+arrayTold(plain, at))
					}
					break
				}
			}
			if r.Intn(6) == 0 { // a result found to be wrong after all
				row, c := 1+r.Intn(b.rows), 1+r.Intn(6)
				quick.Forget("Data", row, c, "forgotten")
				plain.Forget("Data", row, c, "forgotten")
				if _, text := b.Cell("Data", row, c); text == "" {
					if b.forgotten == nil {
						b.forgotten = map[[2]int]bool{}
					}
					b.forgotten[[2]int{row, c}] = true // only formulas are
				}
			}
		}
	}
	t.Logf("%d formulas, %d unknown", asked, unknown)
	if unknown > asked/2 {
		t.Error("most of them unknown: that says little")
	}
}

func arrayTold(e *Engine, row int) string {
	var b strings.Builder
	if a, ok := e.ArrayOf("Data", row, 8); ok {
		fmt.Fprintf(&b, " %d×%d", a.Rows, a.Cols)
		for _, v := range a.V {
			b.WriteString(" " + told(v))
		}
		delete(e.arrays, key("Data", row, 8)) // the next formula stands there too
	}
	return b.String()
}

func told(v Value) string {
	return fmt.Sprintf("%v %v %q %v %s", v.Kind, v.Num, v.Str, v.Bool, v.Why())
}

func short(s string) string { return s[:min(len(s), 300)] }

// Compare a whole column in place with the same search on a copy with an
// explicit last blank. Include runs of equals, unlike kinds and disorder:
// on these the midpoint and the end of the run can both change the answer.
func TestApproxColumn(t *testing.T) {
	r := rand.New(rand.NewSource(91))
	c := &ctx{e: New(&keptBook{rows: 512, cols: 3})}
	for size := 1; size <= 512; size++ {
		table, copied := make([]Value, size*3), make([]Value, size+1)
		for i := range size {
			v := []Value{num(1), num(1), num(2), num(0), str("a"), errv(ErrNA), {}}[r.Intn(7)]
			table[3*i], copied[i] = v, v
		}
		for _, x := range []Value{{}, num(1), num(1.5), num(2), num(3), str("a")} {
			for _, n := range []int{size + 1, size * 2, maxRows} {
				got := c.approxIndex(table, 3, n, x, true)
				if want := c.approxIndex(copied, 1, n, x, false); got != want {
					t.Fatalf("size %d of %d, %v: got %d, want %d", size, n, x, got, want)
				}
			}
		}
	}
	// Work counts the search steps, but would miss a slice copy per row.
	column := Value{Kind: Ref, Ref: &RefV{Sheet: "Data", Areas: []Area{{1, 1, maxRows, 1}}}}
	keys := make([]Value, 512)
	for i := range keys {
		keys[i] = num(float64(i))
	}
	if n := testing.AllocsPerRun(20, func() {
		if c.approxOver(column, keys, len(keys), num(511)) != 511 {
			t.Fatal("missed last key")
		}
	}); n != 0 {
		t.Errorf("search allocated %g times", n)
	}
}

func TestJoinedMatchAsPlain(t *testing.T) {
	b := growthBook(96, joinedMatches[0])
	b.cells[[2]int{2, 1}], b.cells[[2]int{2, 2}] = str("a"), str("bc")
	b.cells[[2]int{3, 1}], b.cells[[2]int{3, 2}] = errv(ErrDiv0), str("x")
	b.cells[[2]int{4, 1}], b.cells[[2]int{4, 2}] = num(1), boolean(true)
	b.cells[[2]int{5, 1}], b.cells[[2]int{5, 2}] = str("x"), str("*")
	b.cells[[2]int{6, 1}], b.cells[[2]int{6, 2}] = str("AB"), str("C")
	b.cells[[2]int{7, 1}], b.cells[[2]int{7, 2}] = str("  a  b  "), str("c")
	b.formulas[[2]int{b.rows, 2}] = `"last"`
	quick, plain := New(b), New(b)
	plain.Plain = true
	check := func(row int, f string) Value {
		t.Helper()
		got, want := quick.Eval("Data", row, 10, f), plain.Eval("Data", row, 10, f)
		if told(got) != told(want) {
			t.Fatalf("%s: kept %s, plain %s", f, told(got), told(want))
		}
		return got
	}
	for _, form := range joinedMatches {
		for row := 2; row <= b.rows; row++ {
			check(row, growthFormula(form, row, b.rows))
		}
	}
	for key, row := range map[string]int{"abc": 2, "a?c": 2, "1TRUE": 4, "x~*": 5, "*last": b.rows, "": b.rows + 1} {
		if got := check(2, fmt.Sprintf(`MATCH("%s",A:A&B:B,0)`, key)); !sameValue(got, num(float64(row))) {
			t.Errorf("%q: got %s, want row %d", key, told(got), row)
		}
	}
	check(2, `MATCH("absent",A:A&B:B,0)`)
	for f, row := range map[string]int{
		`MATCH("a bc",TRIM(A:A)&B:B,0)`:          7,
		`MATCH("",TRIM(A:A)&B:B,0)`:              b.rows + 1,
		`MATCH("-",LOWER(CLEAN(A:A&"-"&B:B)),0)`: b.rows + 1,
	} {
		if got := check(2, f); !sameValue(got, num(float64(row))) {
			t.Errorf("%s: got %s, want row %d", f, told(got), row)
		}
	}
	// Outside array evaluation the same text reads just the current row.
	b.array = false
	for row := 2; row <= 7; row++ {
		check(row, "TRIM(A:A)&UPPER(B:B)")
	}
	b.array = true
	// Even a hit in the first rows depends on the rest of the joined array.
	for _, e := range []*Engine{quick, plain} {
		e.Forget("Data", b.rows, 2, "not available")
	}
	for _, form := range joinedMatches {
		if got := check(2, growthFormula(form, 2, b.rows)); !unknownValue(got) {
			t.Errorf("%s after Forget: got %s", form, told(got))
		}
	}
}

func TestWholeLookupsAsPlain(t *testing.T) {
	for _, form := range []string{"MATCH(ROW(),H:H,1)", "VLOOKUP(ROW(),H:I,2,TRUE)", "VLOOKUP(ROW()+0.5,H:I,2,TRUE)", "LOOKUP(ROW(),H:H,F:F)", "LOOKUP(ROW(),H:H)", "LOOKUP(ROW(),H:I)"} {
		b := growthBook(150, form)
		// The final key is in the very last filled row of the sheet.
		for row := 2; row <= b.rows; row++ {
			b.cells[[2]int{row, 9}] = num(-float64(row))
		}
		quick, plain := New(b), New(b)
		plain.Plain = true
		for row := 2; row <= b.rows; row++ {
			got, want := quick.Compute("Data", row, 10), plain.Compute("Data", row, 10)
			if want.Kind != Number || got.Kind != Number || got.Num != want.Num {
				t.Fatalf("%s row %d: got %s, want %s", form, row, told(got), told(want))
			}
		}
	}
}

// Ask enough different questions to get past both the kept totals and the
// first plain readings. Then extend the column, sometimes past a risky cell.
func TestOrderedTextCountAsPlain(t *testing.T) {
	r := rand.New(rand.NewSource(42))
	for _, last := range []string{"AA1", "co-op", "é", "", "unknown"} {
		b := &keptBook{rows: 96, cols: 5, cells: map[[2]int]Value{}, formulas: map[[2]int]string{}}
		for row := 1; row < b.rows; row++ {
			values := []Value{num(1), boolean(true), errv(ErrNA), {}, str("001"), str("aA1"), str("AA1"), str("aA10"), str("Z9"), str("b")}
			b.cells[[2]int{row, 4}] = values[r.Intn(len(values))]
		}
		if last == "unknown" {
			b.formulas[[2]int{b.rows, 4}] = `CUBEVALUE("x","y")`
		} else {
			b.cells[[2]int{b.rows, 4}] = str(last)
		}
		quick, plain := New(b), New(b)
		plain.Plain = true
		for _, span := range []string{"D1:D64", "D:D", "D1:D64", "D2:D96"} {
			for _, op := range []string{"<", "<=", ">", ">="} {
				for _, word := range []string{"c", "d", "e", "f", "g", "h", "i", "j", "Aa1", "AA10", "a", "Z9", "coop", "co-op", "K", "1", "TRUE", "a*"} {
					f := fmt.Sprintf(`COUNTIF(%s,"%s%s")`, span, op, word)
					got, want := quick.Eval("Data", 1, 5, f), plain.Eval("Data", 1, 5, f)
					if told(got) != told(want) {
						t.Fatalf("last %q, %s: kept %s, plain %s", last, f, told(got), told(want))
					}
				}
			}
		}
	}
}

// Where the two orders disagree, the count can still be known inside
// a larger formula. Compare both results and reasons for unknowns.
func TestOrderedNamesAsPlain(t *testing.T) {
	for _, form := range []string{`COUNTIF(A:A,">"&t)`, `COUNTIF(W,"<="&w)`, `COUNTIF(W,"<"&w)+COUNTIF(W,">="&w)`} {
		b := growthBook(150, form)
		quick, plain := New(b), New(b)
		plain.Plain = true
		for row := 2; row <= b.rows; row++ {
			got, want := quick.Compute("Data", row, 10), plain.Compute("Data", row, 10)
			if told(got) != told(want) {
				t.Fatalf("%s row %d: kept %s, plain %s", form, row, told(got), told(want))
			}
		}
	}
}

// Check both orders and the first pass separately: equal counts can hide
// different matching rows, and a retry of the whole formula can then hide
// a wrong explanation. The last disagreement must survive even when one
// of the two texts isn't in the index.
func TestOrderedTextCutsAsPlain(t *testing.T) {
	e := New(&keptBook{})
	r := rand.New(rand.NewSource(733))
	words := []string{"", "a", "A", "A A", "aa", "a-a", "a'a", "a!a", "a_a", "a a", "A-Á", "a-", "a--", "a'aa",
		"Åsa", "Äsa", "äSA", "A\u030asa", "café noir", "cafe\u0301 noir", "ß", "ss", "İ", "i", "K", "K", "ñ", "n", "Σ", "ς",
		"a\u00a0a", "a–a", "a-\u0301a", "å\u0301sa", "āsa", "æ", "x²", "þ", "漢", "\t", "\x01", "a\u00ada", "a\u200ba"}
	queries := append(words, "a?b", "a'b", "a!b", "a*b", "a-b", "ā", "å", "x2", "ae", "th")
	for range 8 {
		k := &column{v: []Value{num(0), {}, boolean(true), errv(ErrNA)}}
		for i := range 90 {
			k.v = append(k.v, str(words[i%len(words)]))
		}
		r.Shuffle(len(k.v), func(i, j int) { k.v[i], k.v[j] = k.v[j], k.v[i] })
		k.wordsInOrder(e) // the next request builds the index
		for _, system := range []textSystem{bothSystems, macSystem, windowsSystem} {
			e.texts.system = system
			for _, op := range []string{"<", "<=", ">", ">="} {
				for _, s := range queries {
					var gotLast, wantLast [2]string
					q := condition{k: k, criterion: criterion{e: e, kind: Text, op: op, text: foldCase(s), unordered: &gotLast}}
					got, ok := q.countWords(e)
					if !ok {
						continue // the criterion itself needs the plain reading
					}
					q.unordered = &wantLast
					want := 0
					for _, v := range k.v {
						if q.match(v) {
							want++
						}
					}
					if got != want || gotLast != wantLast {
						t.Fatalf("system %d, %s%q: got %d, %q; want %d, %q", system, op, s, got, gotLast, want, wantLast)
					}
				}
			}
		}
	}
}

func TestFirstWholeMatchAsPlain(t *testing.T) {
	b := growthBook(100, "MATCH(1,(A:A=t)*(B:B=g),0)")
	quick, plain := New(b), New(b)
	plain.Plain = true
	check := func(row int, text string) Value {
		t.Helper()
		got, want := quick.Eval("Data", row, 10, text), plain.Eval("Data", row, 10, text)
		if told(got) != told(want) {
			t.Fatalf("%s: kept %s, plain %s", text, told(got), told(want))
		}
		return got
	}
	for r := 2; r <= b.rows; r++ {
		check(r, fmt.Sprintf("MATCH(1,(A:A=A%d)*(B:B=B%d),0)", r, r))
		check(r, fmt.Sprintf("XMATCH(1,(A:A=A%d)*(B:B=B%d),0)", r, r))
	}
	if got := check(2, `MATCH(1,(A:A="")*(B:B=""),0)`); !sameValue(got, num(101)) {
		t.Errorf("first blank: %s", told(got))
	}
	for _, text := range []string{`XMATCH(1,(A:A="")*(B:B=""),0,-1)`, `MATCH(1,(A:A="")*(B1:B101=""),0)`, `MATCH(1,(A2:A1048576="")*(B:B=""),0)`, `MATCH(1,(A:A="missing")*(B:B=0),0)`} {
		check(2, text)
	}
	for _, e := range []*Engine{quick, plain} {
		e.Forget("Data", b.rows, 2, "not available")
	}
	check(2, "MATCH(1,(A:A=A2)*(B:B=B2),0)")
}
