package excel

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"math"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Refusal is a small thing in a file, and whether Excel calls the file
// damaged for it. `scripts/oracle.sh refusals` asks both Excels again.
type Refusal struct {
	Error   string // a result stored as an error, <c t="e"><v>…</v></c>
	Formula string // or a formula
	Chain   string // or the cells calcChain lists, where B1 alone holds a formula
	Refused bool
}

func (r Refusal) String() string {
	if r.Error != "" {
		return "a stored " + r.Error
	}
	if r.Chain != "" {
		return "calcChain of " + r.Chain
	}
	return "=" + r.Formula
}

// Book is a workbook that holds it and little else.
func (r Refusal) Book() []byte {
	w := NewWriter()
	w.Sheet("S")
	w.Cell(1, 1, Num(1), "")
	if r.Error != "" {
		w.Cell(1, 2, Value{Kind: Error, Str: r.Error}, "")
	} else if r.Chain != "" {
		w.Formula(1, 2, "A1+1", Plain)
	} else {
		kind := Plain
		if strings.HasPrefix(r.Formula, "SORTBY") {
			kind = Dynamic
		}
		w.Formula(1, 2, r.Formula, kind)
	}
	b, _ := w.Bytes()
	if r.Chain != "" {
		b = withChain(b, strings.Fields(strings.Replace(r.Chain, "nothing", "", 1)))
	}
	return b
}

// withChain adds a calcChain part that lists cells of the first sheet.
func withChain(b []byte, cells []string) []byte {
	const head = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"
	zr, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		panic(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	put := func(name, text string) {
		if w, err := zw.Create(name); err != nil {
			panic(err)
		} else if _, err := io.WriteString(w, text); err != nil {
			panic(err)
		}
	}
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			panic(err)
		}
		part, err := io.ReadAll(r)
		if err != nil {
			panic(err)
		}
		text := string(part)
		switch f.Name {
		case "[Content_Types].xml":
			text = strings.Replace(text, "</Types>", `<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>`, 1)
		case "xl/_rels/workbook.xml.rels":
			text = strings.Replace(text, "</Relationships>", `<Relationship Id="rIdChain" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`, 1)
		}
		put(f.Name, text)
	}
	list := ""
	for _, c := range cells {
		list += `<c r="` + c + `" i="1"/>`
	}
	put("xl/calcChain.xml", head+`<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`+list+`</calcChain>`)
	if err := zw.Close(); err != nil {
		panic(err)
	}
	return out.Bytes()
}

// Refusals are the answers of both Excels.
var Refusals = []Refusal{
	{Chain: "B1"}, {Chain: "B1 B1"}, {Chain: "B1 A1", Refused: true}, {Chain: "B1 Z9", Refused: true}, {Chain: "nothing", Refused: true},
	{Error: "#NULL!"}, {Error: "#DIV/0!"}, {Error: "#VALUE!"}, {Error: "#REF!"}, {Error: "#NAME?"}, {Error: "#NUM!"}, {Error: "#N/A"},
	{Error: "#GETTING_DATA"},
	{Error: "#SPILL!", Refused: true}, {Error: "#CALC!", Refused: true}, {Error: "#FIELD!", Refused: true},
	{Error: "#BLOCKED!", Refused: true}, {Error: "#CONNECT!", Refused: true}, {Error: "#BUSY!"},
	{Error: "#UNKNOWN!", Refused: true}, {Error: "#PYTHON!", Refused: true}, {Error: "#EXTERNAL!", Refused: true}, {Error: "#TIMEOUT!", Refused: true}, {Error: "#NOPE!", Refused: true},
	{Formula: "9.99999999999999E+307*1"}, {Formula: "-9.99999999999999E+307"}, {Formula: `LEN("1E308")`},
	{Formula: "1E308*10", Refused: true}, {Formula: "-1E+308", Refused: true}, {Formula: "SUM({1,1E308})", Refused: true},
	{Formula: "1E309", Refused: true},
	{Formula: "SUMIF(A1:A3,1)"}, {Formula: "SUMIF(A1:A3,1,A1:A3)"}, {Formula: "SUMIF(A1:A3,)"}, {Formula: "SUMIFS(A1:A3,A1:A3,)"},
	{Formula: "SUMIF(A1:A3,1,)", Refused: true}, {Formula: "AVERAGEIF(A1:A3,1,)", Refused: true},
	{Formula: "SORTBY(A1:A3,A1:A3,)"}, {Formula: "SORTBY(A1:A3,A1:A3,1)"},
	{Formula: "SORTBY(A1:A3,A1:A3,,A1:A3)", Refused: true},

	// The rest of what excel_loads.txt (package formula) was asked by typing,
	// a few of each sort in a file, where Excel takes a little more: a longer
	// text, a LET with an even count, a table there is not. Not here:
	// =SUM((1,2)), refused when typed, which hangs desktop Excel in a file.
	{Formula: "ABS(A1,A1)", Refused: true}, {Formula: "ABS()", Refused: true}, {Formula: "ROUND(A1)", Refused: true}, {Formula: "RAND(1)", Refused: true},
	{Formula: "SUMIFS(A1:A3,A1:A3,1,A1:A3)", Refused: true}, {Formula: "NOPE(1,,2)"}, {Formula: "Nope[x]"},
	{Formula: "COUNTIF(A1:A3*1,1)", Refused: true}, {Formula: "COUNTIF({1,2},1)", Refused: true}, {Formula: "COUNTIF(-A1:A3,1)", Refused: true},
	{Formula: "COUNTIF(INT(A1:A3),1)", Refused: true}, {Formula: "COUNTIF(IF(1,A1:A3*1),1)"}, {Formula: "RANK(1,{1,2})", Refused: true},
	{Formula: "1 2", Refused: true}, {Formula: "A1 1", Refused: true}, {Formula: "1=>2", Refused: true}, {Formula: "1+*2", Refused: true},
	{Formula: "1++1"}, {Formula: "1,2", Refused: true}, {Formula: "SUM(1;2)", Refused: true},
	{Formula: "1.5.2", Refused: true}, {Formula: "$A$0", Refused: true}, {Formula: "SUM(A1:)", Refused: true}, {Formula: `"a"'b'`, Refused: true},
	{Formula: "SUM({1,2;3})", Refused: true}, {Formula: `{"a" "b"}`, Refused: true}, {Formula: "SUM({1,A1})", Refused: true},
	{Formula: "IF(A1=#SPILL!,1,2)", Refused: true}, {Formula: "IF(A1=#BLOCKED!,1,2)", Refused: true},
	{Formula: `LEN("` + strings.Repeat("q", 255) + `")`}, {Formula: `LEN("` + strings.Repeat("q", 256) + `")`},
	{Formula: nested(64)}, {Formula: nested(65)}, {Formula: nested(66), Refused: true},
	{Formula: "_xlfn.LET(_xlpm.x,1)"}, {Formula: "_xlfn.LET(_xlpm.x)", Refused: true}, {Formula: "_xlfn.LET(_xlpm.x,1,_xlpm.y,2)"},
	{Formula: "_xlfn.LET(_xlpm.rate,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.rate(5))"}, {Formula: "_xlfn.LET(_xlpm.n,_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y),_xlpm.n(1,2))"},
	// A LET's name: typed, all but k2 and r1c1 are refused.
	{Formula: "_xlfn.LET(_xlpm.k2,5,_xlpm.k2+1)"}, {Formula: "_xlfn.LET(_xlpm.r2,5,_xlpm.r2+1)"}, {Formula: "_xlfn.LET(_xlpm.c5,5,_xlpm.c5+1)"}, {Formula: "_xlfn.LET(_xlpm.rc2,5,_xlpm.rc2+1)"}, {Formula: "_xlfn.LET(_xlpm.r1c1,5,_xlpm.r1c1+1)"}, {Formula: "_xlfn.LET(_xlpm.x.y,5,_xlpm.x.y+1)"}, {Formula: "_xlfn.LET(_xlpm.true,5,_xlpm.true+1)"}, {Formula: "_xlfn.LET(_xlpm.2x,5,_xlpm.2x+1)", Refused: true},
	{Formula: "_xlfn.LAMBDA()", Refused: true}, {Formula: "_xlfn.MAP(A1:A3)", Refused: true}, {Formula: "_xlfn._xlws.FILTER(A1:A3)", Refused: true},
}

func nested(n int) string { return strings.Repeat("ABS(", n) + "1" + strings.Repeat(")", n) }

// storedErrors are the errors a cell's <v> may hold: any other, and Excel
// calls the file damaged, whatever metadata the cell has (asked with
// #SPILL!'s own). It stores #VALUE! there, the real error in the metadata.
var storedErrors = map[string]bool{"#NULL!": true, "#DIV/0!": true, "#VALUE!": true, "#REF!": true, "#NAME?": true, "#NUM!": true, "#N/A": true, "#GETTING_DATA": true, "#BUSY!": true}

// refusal finds in a workbook what Refusals says Excel will not open.
func refusal(data []byte) string {
	b, err := ReadBook(data)
	if err != nil {
		return err.Error()
	}
	for _, s := range b.Sheets {
		for _, c := range s.Sorted() {
			at := s.Name + "!" + grid.CellName(c.Row, c.Col)
			if c.StoredError != "" && !storedErrors[c.StoredError] {
				return fmt.Sprintf("%s stores the error %s as it is, where Excel stores #VALUE! and metadata", at, c.StoredError)
			}
			if why := unloadable(c.Formula); why != "" {
				return fmt.Sprintf("%s: =%s: %s", at, c.Formula, why)
			}
		}
	}
	return ""
}

var (
	quotedText = regexp.MustCompile(`"(?:[^"]|"")*"|'(?:[^']|'')*'`)
	numberText = regexp.MustCompile(`(?i)(?:^|[^\w.$!])(\d+(?:\.\d*)?(?:E[+-]?\d+)?)`)
	pickyCall  = regexp.MustCompile(`(?i)(?:^|[^\w.])(SUMIF|AVERAGEIF|SORTBY)\(`)
)

// unloadable says why Excel cannot load a formula, for the ways seen: by
// checks of its own for the first ones found, then by sheets' rule.
func unloadable(f string) string {
	stored := f
	f = quotedText.ReplaceAllStringFunc(f, func(s string) string { return strings.Repeat("_", len(s)) })
	for _, m := range numberText.FindAllStringSubmatch(f, -1) {
		if n, _ := strconv.ParseFloat(m[1], 64); n >= 1e308 || math.IsInf(n, 0) {
			return "the number " + m[1] + " is above 9.99999999999999E+307"
		}
	}
	for _, m := range pickyCall.FindAllStringSubmatchIndex(f, -1) {
		name, args := strings.ToUpper(f[m[2]:m[3]]), arguments(f[m[1]:])
		if len(args) > 2 && args[2] == "" && (name != "SORTBY" || len(args) > 3) {
			return name + "'s third argument is empty"
		}
	}
	if err := formula.Loadable(formula.ToFile(stored)); err != nil {
		return err.Error()
	}
	return ""
}

// arguments splits what follows a call's opening parenthesis.
func arguments(f string) []string {
	var out []string
	depth, from := 0, 0
	for i, c := range f {
		switch c {
		case '(', '{', '[':
			depth++
		case '}', ']':
			depth--
		case ')':
			if depth == 0 {
				return append(out, strings.TrimSpace(f[from:i]))
			}
			depth--
		case ',':
			if depth == 0 {
				out, from = append(out, strings.TrimSpace(f[from:i])), i+1
			}
		}
	}
	return append(out, strings.TrimSpace(f[from:]))
}
