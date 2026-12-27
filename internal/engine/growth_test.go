package engine

import (
	_ "embed"
	"fmt"
	"math"
	"os"
	"regexp"
	list "slices"
	"strings"
	"testing"
	"time"
)

// growthForms are functions as they are written in a column of a large sheet, in place of
// what their arguments' names give (formOf). R is a whole column, S another one, each of
// numbers, T one of texts, W one of names with punctuation and accents, C one of numbers
// with decimals kept as text, G one of texts that twenty rows share, D one of dates;
// r, s, t, w, g, d the cell of it in the formula's own row.
var growthForms = map[string]string{
	"AGGREGATE": "AGGREGATE(9,6,R)", "BYCOL": "BYCOL(R,LAMBDA(x,SUM(x)))", "BYROW": "SUM(BYROW(R,LAMBDA(x,x+r)))",
	"CHOOSECOLS": "SUM(CHOOSECOLS(R,1))", "CHOOSEROWS": "CHOOSEROWS(R,ROW())", "CONCAT": "LEN(CONCAT(R))", "TEXTJOIN": `LEN(TEXTJOIN(",",TRUE,R))`,
	"DROP": "ROWS(DROP(R,1))", "TAKE": "TAKE(R,-1)", "FILTER": "ROWS(FILTER(R,G=g))", "FREQUENCY": "SUM(FREQUENCY(R,r))", "GROUPBY": "ROWS(GROUPBY(G,R,LAMBDA(x,SUM(x))))", "PIVOTBY": "ROWS(PIVOTBY(G,G,R,LAMBDA(x,SUM(x))))",
	"HSTACK": "COLUMNS(HSTACK(R,S))", "VSTACK": "ROWS(VSTACK(R,S))", "INDEX": "INDEX(R,ROW()-1)", "INDIRECT": `INDIRECT("D"&ROW())`, "LET": "LET(x,SUM(R),r/x)", "LAMBDA": "LAMBDA(x,x/SUM(R))(r)",
	"LINEST": "LINEST(R,S)", "LOGEST": "LOGEST(R,S)", "GROWTH": "GROWTH(R,S,s)", "TREND": "TREND(R,S,s)", "MAP": "SUM(MAP(R,LAMBDA(x,x*r)))", "REDUCE": "REDUCE(0,R,LAMBDA(a,x,a+x))", "SCAN": "SUM(SCAN(0,R,LAMBDA(a,x,a+x)))",
	"MAKEARRAY": "SUM(MAKEARRAY(3,3,LAMBDA(a,b,a*b)))", "MMULT": "MMULT(TRANSPOSE(R),S)", "OFFSET": "SUM(OFFSET($D$2,0,0,ROW()-1,1))", "SEQUENCE": "SUM(SEQUENCE(5))", "SORT": "INDEX(SORT(R),ROW()-1)", "SORTBY": "INDEX(SORTBY(R,S),ROW()-1)",
	"SUBTOTAL": "SUBTOTAL(9,R)", "SUMPRODUCT": "SUMPRODUCT((G=g)*R)", "UNIQUE": "ROWS(UNIQUE(G))", "TOCOL": "ROWS(TOCOL(R))", "TOROW": "COLUMNS(TOROW(R))", "TRANSPOSE": "COLUMNS(TRANSPOSE(R))", "TRIMRANGE": "ROWS(TRIMRANGE(R))",
	"HLOOKUP": "HLOOKUP(\"d\",$A$1:$H$N,ROW()-1,FALSE)", "VLOOKUP": "VLOOKUP(t,$A$1:$H$N,4,FALSE)", "LOOKUP": "LOOKUP(ROW(),$H$2:$H$N,R)", "MATCH": "MATCH(t,T,0)", "XMATCH": "XMATCH(t,T)", "XLOOKUP": "XLOOKUP(t,T,R)",
	"COUNTIF": "COUNTIF(G,g)", "SUMIF": "SUMIF(G,g,R)", "AVERAGEIF": "AVERAGEIF(G,g,R)", "COUNTIFS": "COUNTIFS(G,g,D,d)", "SUMIFS": "SUMIFS(R,G,g,D,d)", "AVERAGEIFS": "AVERAGEIFS(R,G,g)", "MAXIFS": "MAXIFS(R,G,g)", "MINIFS": "MINIFS(R,G,g)",
	"IRR": "IRR(R)", "MIRR": "MIRR(R,0.1,0.1)", "NPV": "NPV(0.1,R)", "XIRR": "XIRR(R,D)", "XNPV": "XNPV(0.1,R,D)", "NETWORKDAYS": "NETWORKDAYS(d,d+30,D)", "NETWORKDAYS.INTL": "NETWORKDAYS.INTL(d,d+30,1,D)", "WORKDAY": "WORKDAY(d,30,D)", "WORKDAY.INTL": "WORKDAY.INTL(d,30,1,D)",
	"ISREF": "ISREF(R)", "ROWS": "ROWS(R)", "COLUMNS": "COLUMNS(R)", "AND": "AND(R)", "OR": "OR(R)", "XOR": "XOR(R)", "PERCENTOF": "PERCENTOF(r,R)", "IF": "SUM(IF(G=g,R))", "GCD": "GCD(R)", "LCM": "LCM(G)", "ROW": "SUM(ROW(R))", "CHOOSE": "SUM(CHOOSE(2,R,S))",
}

var joinedMatches = []string{
	"MATCH(t&g,A:A&B:B,0)",
	"MATCH(1,(A:A=t)*(B:B=g),0)",
	"MATCH(TRIM(t)&g,TRIM(A:A)&B:B,0)",
	"MATCH(UPPER(t)&g,UPPER(A:A)&B:B,0)",
	`MATCH(LOWER(CLEAN(t&"-"&g)),LOWER(CLEAN(A:A&"-"&B:B)),0)`,
	`MATCH(SUBSTITUTE(t," ","-")&LEFT(g,4),SUBSTITUTE(A:A," ","-")&LEFT(B:B,4),0)`,
}

// growthMore are ways of writing a column that functions alone do not show.
var growthMore = []string{
	"MATCH(ROW(),H:H,1)", "VLOOKUP(ROW(),H:I,2,TRUE)", "LOOKUP(ROW(),H:H,F:F)", "LOOKUP(ROW(),H:H)", "LOOKUP(ROW(),H:I)",
	"STDEV($D$2:r)", "SUM($D$2:r)", "COUNTIF($B$2:b,g)", "COUNTIF($A$2:a,t)", "SUMIF($B$2:b,g,$D$2:r)", "SUMIFS($D$2:r,$B$2:b,g,$F$2:f,\">=\"&d)", "MAX($D$2:r)", "SUM(r:$D$N)", "AVERAGE($D$2:r)", "RANK(r,R)", "SUM(D:D)", "MATCH(t,A:A,0)", "COUNTIF(A:A,t)", `COUNTIF(I:I,">"&i)`, `COUNTIF(A:A,">"&t)`, `COUNTIF(W,"<="&w)`,
	"IF(COUNTIF(T,t)>1,\"Yes\",\"No\")", "r/SUM(R)", "r/SUMIF(G,g,R)", "COUNTIF(R,\">\"&r)", "SUMIF(D,\"<=\"&d,R)", "SUMIFS(R,D,\">=\"&d,D,\"<\"&d+30)", "SUMPRODUCT((G=g)*(D=d)*R)", "SUMPRODUCT((G=g)*(R>r))", "SUMPRODUCT(--(R>r))", "SUMPRODUCT((R=r)/COUNTIF(R,R))",
	"INDEX(R,MATCH(t,T,0))", "INDEX(R,MATCH(1,(T=t)*(D=d),0))", "XLOOKUP(1,(T=t)*(D=d),R)", "XLOOKUP(t&d,T&D,R)", "MATCH(t&\"*\",T,0)", "COUNTIF(T,\"*\"&t&\"*\")", "MATCH(ROW(),$H$2:$H$N,1)", "MATCH(ROW(),$H$2:$H$N)", "XLOOKUP(t,T,R,,0,-1)", "XLOOKUP(r,R,S,,-1)", "ISNUMBER(MATCH(t,T,0))",
	"ISNUMBER(SEARCH(t,T))", "SUMPRODUCT(--ISNUMBER(SEARCH(t,T)))", "MAX(IF(G=g,R))", "SUM((G=g)*R)", "SUM(FILTER(R,G=g))", "TEXTJOIN(\",\",TRUE,FILTER(T,G=g))", "ROWS(UNIQUE(FILTER(D,G=g)))", "COUNTIFS(G,g,R,\">\"&r)+1", "SUBTOTAL(9,$D$2:r)", "LARGE(R,ROW()-1)", "SMALL(R,ROW()-1)", "PERCENTILE(R,0.9)", "(r-AVERAGE(R))/STDEV(R)",
	"N(j)+r", "IF(ROW()=2,r,j+r)", "MAX(j,r)", "LOOKUP(2,1/(G=g),R)", "SUMPRODUCT(R,S)", "AVERAGEIF(G,\"<>\"&g,R)", "COUNTIF(C,c)", "SUMIF(C,c,R)", "MATCH(c,C,0)",
}

// growsByNature are those of the forms above of which each row looks at every row, and
// why nothing is kept that would spare it: docs/deferred.md tells of them. Written as here.
var growsByNature = map[string]string{
	"STDEV($D$2:r)":   "each mean changes all earlier squared deviations",
	"WORKDAY(d,30,D)": "holidays as long as the sheet", "WORKDAY.INTL(d,30,1,D)": "holidays as long as the sheet",
	"NETWORKDAYS(d,d+30,D)": "holidays as long as the sheet", "NETWORKDAYS.INTL(d,d+30,1,D)": "holidays as long as the sheet",
	"SUMIF(D,\"<=\"&d,R)":               "the rows added up are half of them",
	"SUMIFS(R,D,\">=\"&d,D,\"<\"&d+30)": "both conditions hold for many rows",
	"COUNTIF(T,\"*\"&t&\"*\")":          "a text within others", "SUMPRODUCT(--ISNUMBER(SEARCH(t,T)))": "a text within others",
	"SUMPRODUCT((R=r)/COUNTIF(R,R))": "a quotient for each row",
	"SUM(MAP(R,LAMBDA(x,x*r)))":      "a LAMBDA for each row", "SUM(BYROW(R,LAMBDA(x,x+r)))": "a LAMBDA for each row",
	"REDUCE(0,R,LAMBDA(a,x,a+x))": "a LAMBDA for each row", "SUM(SCAN(0,R,LAMBDA(a,x,a+x)))": "a LAMBDA for each row",
	"ROWS(GROUPBY(G,R,LAMBDA(x,SUM(x))))": "a LAMBDA for each group", "ROWS(PIVOTBY(G,G,R,LAMBDA(x,SUM(x))))": "a LAMBDA for each group",
}

//go:embed signatures.txt
var growthSignatures string

func formOf(name, args string) string {
	if f, ok := growthForms[name]; ok {
		return f
	}
	var out []string
	other := false
	for _, a := range strings.Split(args, ",") {
		if a == "" || strings.HasPrefix(a, "[") {
			break
		}
		a = strings.TrimSuffix(a, "*")
		switch {
		case regexp.MustCompile(`^(array|array1|array_x|known_y's|range|ref|ref1|reference|number1|value1|values|data_array)$`).MatchString(a) && !strings.HasPrefix(name, "IS"):
			out = append(out, "R")
		case regexp.MustCompile(`^(array2|array_y|known_x's)$`).MatchString(a):
			out = append(out, "S")
		case strings.Contains(a, "date") || a == "serial_number":
			out = append(out, "d")
		case strings.Contains(a, "text"):
			out = append(out, "t")
		case a == "k" || a == "quart":
			out = append(out, map[bool]string{true: "0.25", false: "3"}[strings.HasPrefix(name, "PERC")])
		case other:
			out = append(out, "2")
		default:
			out, other = append(out, "r"), true
		}
	}
	return name + "(" + strings.Join(out, ",") + ")"
}

var growthWords = regexp.MustCompile(`"[^"]*"|\$?\b[A-Za-z][A-Za-z0-9.]*\b[(:]?|\$[A-Z]\$\d+`)

func growthFormula(form string, row, n int) string {
	at := func(c string) string { return fmt.Sprintf("%s%d", c, row) }
	all := func(c string) string { return fmt.Sprintf("$%s$2:$%s$%d", c, c, n) }
	form = strings.ReplaceAll(form, "$N", fmt.Sprintf("$%d", n))
	return growthWords.ReplaceAllStringFunc(form, func(s string) string {
		switch s {
		case "R":
			return all("D")
		case "S":
			return all("E")
		case "T":
			return all("A")
		case "W":
			return all("G")
		case "w":
			return at("G")
		case "G":
			return all("B")
		case "D":
			return all("F")
		case "C":
			return all("C")
		case "c":
			return at("C")
		case "r":
			return at("D")
		case "s":
			return at("E")
		case "t", "a":
			return at("A")
		case "g", "b":
			return at("B")
		case "d":
			return at("F")
		case "f":
			return at("F")
		case "i":
			return at("I")
		case "j":
			return fmt.Sprintf("J%d", row-1)
		case "r:":
			return at("D") + ":"
		}
		return s
	})
}

func growthBook(n int, form string) *keptBook {
	b := &keptBook{cells: map[[2]int]Value{}, formulas: map[[2]int]string{}, rows: n, cols: 10}
	b.array = list.Contains(joinedMatches, form) || strings.Contains(form, "IF(G=g") || strings.Contains(form, "(1,(T=t)") || strings.HasPrefix(form, "SUM((")
	for i, h := range strings.Split("a,b,c,d,e,f,g,h,i,j", ",") {
		b.cells[[2]int{1, i + 1}] = str(h)
	}
	names := [...]string{"Café noir", "CAFÉ-Noir", "caféNoir", "Café!Noir", "Café_Noir", "O'Brien", "Åsa Lind"}
	for row := 2; row <= n; row++ {
		x := row * 7919 % n
		b.cells[[2]int{row, 1}] = str(fmt.Sprintf("item %d", x))
		b.cells[[2]int{row, 2}] = str(fmt.Sprintf("group %d", x%(n/20)))
		b.cells[[2]int{row, 3}] = str(fmt.Sprintf("%d.%02d", x*7919%10000/100, x*7919%100)) // 38.98, kept as text
		b.cells[[2]int{row, 4}] = num(float64(x*31%n) + 1)
		b.cells[[2]int{row, 5}] = num(float64(x*17%n) + 0.5)
		b.cells[[2]int{row, 6}] = num(float64(45000 + x%(n/2)))
		if row == 2 {
			b.cells[[2]int{row, 7}] = str("A\u00a0B") // one variant must not turn the index off
		} else {
			b.cells[[2]int{row, 7}] = str(fmt.Sprintf("%s %d", names[row%len(names)], x))
		}
		b.cells[[2]int{row, 8}] = num(float64(row))
		b.cells[[2]int{row, 9}] = str(fmt.Sprintf("item%d", x))
		b.formulas[[2]int{row, 10}] = growthFormula(form, row, n)
	}
	return b
}

func BenchmarkJoinedMatch(b *testing.B) {
	for _, form := range joinedMatches {
		b.Run(form, func(b *testing.B) {
			book := growthBook(20_001, form)
			for b.Loop() {
				e := New(book)
				for row := 2; row <= book.rows; row++ {
					if got := e.Compute("Data", row, 10); !sameValue(got, num(float64(row))) {
						b.Fatalf("row %d: got %s", row, told(got))
					}
				}
			}
		})
	}
}

// Of a column of a formula each row costs about as much in a sheet of four times the rows,
// whatever function it is of: the work is counted, in cells read and steps as long, so that
// no machine and nothing beside it makes a difference. What grows by nature is named in
// growsByNature, and docs/deferred.md. TIMES=1 prints the time too, which shows work that
// is not counted: that the limit for a calculation would not end.
func TestGrowth(t *testing.T) {
	forms := list.Concat(joinedMatches, growthMore)
	for _, l := range strings.Split(growthSignatures, "\n") {
		if name, args, ok := strings.Cut(strings.TrimSuffix(strings.TrimSpace(l), ")"), "("); ok && !strings.HasPrefix(l, "#") {
			if f := formOf(name, args); !list.Contains(forms, f) {
				forms = append(forms, f)
			}
		}
	}
	const small, large = 300, 1200
	times := os.Getenv("TIMES") != ""
	for _, form := range forms {
		t.Run(form, func(t *testing.T) {
			t.Parallel()
			cost := func(n int, most float64) (work float64, took time.Duration, unknown int, sample Value) {
				e, start := New(growthBook(n, form)), time.Now()
				for row := 2; row <= n; row++ {
					v := e.Compute("Data", row, 10)
					if v.Kind == Error {
						unknown++
					}
					if sample = v; !times && float64(e.Work()) > most*float64(n) {
						break // it grows, however the rest goes
					}
				}
				return float64(e.Work()) / float64(n), time.Since(start) / time.Duration(n), unknown, sample
			}
			a, at, _, _ := cost(small, math.Inf(1))
			b, bt, bad, v := cost(large, 2*a+20)
			grows := b > 2*a+20
			if times {
				fmt.Printf("%6.1f %6.1f  %8s %8s  x%.1f  %-50s %v %v\n", a, b, at, bt, float64(bt)/float64(at), growthFormula(form, 9, large), v.Str, bad)
				return
			}
			if why, known := growsByNature[form]; grows != known {
				if known {
					t.Errorf("%s does not grow any more (%.0f a row, then %.0f): take it from growsByNature and docs/deferred.md (%s)", form, a, b, why)
				} else {
					t.Errorf("=%s: %.0f steps a row in a sheet of %d rows, %.0f and maybe more in one of %d", growthFormula(form, 9, large), a, small, b, large)
				}
			}
		})
	}
}
