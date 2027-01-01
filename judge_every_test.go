package sheets_test

import (
	"errors"
	"fmt"
	"maps"
	"math/rand"
	"os"
	"regexp"
	"runtime/debug"
	"slices"
	"strconv"
	"strings"
	"sync"
	"testing"

	"github.com/eemax/sheets"
	"github.com/eemax/sheets/internal/cli"
)

// A judge of every command there is. The one of judge_test.go works out what a
// formula has to read; this one asks what a command is about. It has the list of
// commands from the program, and for each some forms with holes for the rows and
// columns they name: «a» is the row a record stands in, [price] the column of that
// name. A form is filled in for the workbook a change was made on, and the change
// made again on another. There the same form is filled in anew, by looking for
// those same records by their names, and run as it stands: that is what the change
// has to have come to, cell by cell with looks, rules, names, tables and charts, or
// it was refused.
//
// Nothing here knows a Way, or how a command is led. A command without a form
// fails the test, so a new one is judged from the day it is there.

// everyBook has three sheets of records with their names in column A. The last
// row, of marks, is there to find columns by, whatever becomes of the headers.
//
//	S: name price qty rate note _ aside, a chart and grouped rows below
//	T: rates, for formulas to read; two groups of rows and a dropdown
//	U: an Excel table, Deals, and the name Best
func everyBook(t testing.TB) *sheets.Workbook {
	var s strings.Builder
	s.WriteString("name\tprice\tqty\trate\tnote\t\taside\n")
	for i, n := range []string{"dun", "ash", "cob", "elm", "bay", "fir"} {
		fmt.Fprintf(&s, "%s\t%d\t%d\t%d\t%s\t\t\n", n, []int{40, 10, 30, 50, 20, 60}[i], 1+i%3, 100+7*i, []string{"D", "", "C", "", "B", ""}[i]) // sizes, not columns
	}
	s.WriteString("\n\nfoot\t=SUM(B2:B7)\nlast\t1\n\nmarks\tprice\tqty\trate\tnote\tgap\taside\tfree\tmore\tfar\n")
	w, err := sheets.New("Every.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(
		sheets.Command{Words: []string{"write", "S!A1"}, Input: s.String()},
		sheets.Command{Words: []string{"write", "T!A1"}, Input: "rates\tlow\thigh\ntoe\t3\t9\nrim\t1\t7\nsap\t2\t8\nugh\t4\t6\n\n\ntfoot\t5\nmarks\tlow\thigh\ttfree\n"},
		sheets.Command{Words: []string{"write", "U!A1"}, Input: "deal\tnet\tcut\nwax\t30\t3\nyew\t10\t1\nzip\t20\t2\nvow\t40\t4\n\n\n\nmarks\tnet\tcut\tufree\n"},
		sheets.Cmd("table", "add", "U!A1:C5", "Deals"),
		sheets.Cmd("name", "T!C2:C5", "Highs"),
		sheets.Cmd("name", "T!B8", "Rate"),
		sheets.Cmd("chart", "add", "T!A1:B5", "--at", "T!F2", "--type", "bar", "--title", "Rates"),
		sheets.Cmd("chart", "add", "S!A1:B7", "--at", "S!K3", "--type", "bar", "--title", "Prices"),
		sheets.Cmd("rows", "group", "T!2:5"),
		sheets.Cmd("cols", "group", "T!B:C"),
		sheets.Cmd("validate", "T!C2:C5", "whole", ">= 1"),
		sheets.Cmd("validate", "T!E2:E5", "date", "between", "2026-03-01", "and", "2026-03-31"),
		sheets.Cmd("cond", "S!C2:C7", "> 2", "bold"),
		sheets.Cmd("cond", "U!A2:E8", "=$B2>15", "bold"), // over the table and beside it: it parts
		sheets.Cmd("note", "S!C3", "ash's"),
	)
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

// occupied is everyBook with something here and there beside the records, right
// next to them and with a gap: what is put in those columns later is of the records
// still, or it cannot be told.
func occupied(t testing.TB, base *sheets.Workbook) *sheets.Workbook {
	c, err := base.Run(sheets.Cmd("set", "S!F3", "kept", "S!F6", "kept", "S!G5", "kept", "S!H4", "kept", "S!H7", "kept",
		"T!D3", "kept", "U!D4", "kept", "S!L2", "kept"))
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

// onKept tells whether a command gives something to a cell that held something
// before all, which is what it was, whatever row stands beside it now: but one
// that says the row reads it, in all its cells.
func onKept(w *sheets.Workbook, late everyForm, last string) bool {
	if strings.Contains(strings.Join(late.words, " "), "«r»") {
		return false
	}
	ls, _ := sheets.Parse(last)
	for _, l := range ls {
		for _, x := range l.Words[1:] {
			if ref, reads := strings.CutPrefix(x, "="); reads && !strings.Contains(ref, "!") {
				x = "S!" + ref
			}
			a, is := sheets.Over(strings.TrimPrefix(x, "="))
			if !is || a.Row2-a.Row1 > 100 || a.Col2-a.Col1 > 100 {
				continue
			}
			for _, p := range jeach(a) {
				for _, by := range []int{-1, 0, 1} { // or is right beside such a one, as of a list of its own
					if p.Col+by > 0 && w.Cell(sheets.Place{Sheet: p.Sheet, Row: p.Row, Col: p.Col + by}).String() == "kept" {
						return true
					}
				}
			}
		}
	}
	return false
}

var everyFile = sync.OnceValue(func() []byte {
	w, _ := sheets.New("other.xlsx")
	c, err := w.Run(sheets.Cmd("set", "S!A1", "name", "S!B1", "rank", "S!A2", "xis", "S!B2", "1", "S!A3", "chi", "S!B3", "2"))
	if err != nil {
		panic(err)
	}
	b, _ := c.After.Bytes()
	return b
})

// An everyForm is a way to say a command. cells: its first word is of cells one by
// one, and it comes to the same said row by row; so the rows may have come apart.
type everyForm struct {
	words []string
	input string
	cells bool
	order bool // it goes by the order of the rows: refused where that is another
	// bare: said without the sheet it is about, which is the first one there; by hand
	// it is said with it.
	bare bool
}

func bare(f everyForm) everyForm {
	f.bare = true
	return f
}

// unsaid takes the name of the first sheet off a command's words, as one gives
// them who does not say it; false where they are about another sheet.
func unsaid(w *sheets.Workbook, c sheets.Command) (sheets.Command, bool) {
	first := ""
	for _, s := range w.Sheets() {
		if v, err := w.View(s); err == nil && v.State == "visible" {
			first = s
			break
		}
	}
	out, off := []string{}, false
	for _, x := range c.Words {
		ref, named := strings.CutPrefix(x, first+"!")
		if off = off || named || x == first; x != first {
			out = append(out, ref)
		}
	}
	c.Words = out
	return c, off
}

// bareForms are of T, which others bring to the front, and take from there.
var bareForms = map[string][]everyForm{
	"set":   forms(cells("set T![tfree]«t.a» 5"), form("set T![tfree]«t.a» =[low]«t.a»*2"), form("set T![tfree]«t.top» =SUM([low]«t.top»:[low]«t.end»)")),
	"write": forms(everyForm{words: []string{"write", "T![tfree]«t.a»"}, input: "wrote\n"}), "clear": forms(cells("clear T![low]«t.a»")),
	"copy": forms(form("copy T![low]«t.a» T![tfree]«t.a»")), "move": forms(form("move T![low]«t.a» T![tfree]«t.a»")),
	"sort": forms(form("sort T!A«t.top»:[high]«t.end» [low]")), "style": forms(cells("style T![low]«t.a» bold")), "cond": forms(cells("cond T![low]«t.a» >~2 bold")),
	"validate": forms(cells("validate T![low]«t.a» whole 1..9")), "note": forms(cells("note T![low]«t.a» look")), "link": forms(cells("link T![low]«t.a» https://example.com")),
	"name": forms(form("name T![low]«t.a» One")), "rows insert": forms(form("rows insert T!«t.a»")), "rows delete": forms(cells("rows delete T!«t.a»")),
	"cols insert": forms(form("cols insert T![low]")), "cols delete": forms(form("cols delete T![low]")), "replace": forms(cells("replace 1 5 T![low]«t.top»:[low]«t.end»")),
	"chart add": forms(form("chart add T!A1:[high]«t.end» --y [high] --at H«t.end» --type line")), "chart delete": forms(form("chart delete T!«F»2")),
	"chart set": forms(form("chart set T!«F»2 --title Other")), "rows fold": forms(form("rows fold T!«t.top»:«t.end»")), "cols fold": forms(form("cols fold T![low]:[high]")),
	"rows ungroup": forms(form("rows ungroup T!«t.a»")), "read": forms(form("read T!A«t.a»"), form("read T")), "filter": forms(form("filter T [low]~>~1"), form("filter T!A1:[high]«t.end» low~>~1")), "fill": forms(form("fill T![low]«t.top»:[low]«t.end» 1 3")), "peek": forms(form("peek T")), "render": forms(form("render T -o x.html")),
}

// toFront are changes that put another sheet first, in place of S.
var toFront = forms(form("sheet move T --first"), form("sheet hide «S»"), form("sheet move «S» --last"), form("sheet add New --before «S»"))

func init() {
	for name, some := range bareForms {
		for _, f := range some {
			everyForms[name] = append(everyForms[name], bare(f))
		}
	}
}

func form(line string) everyForm  { return everyForm{words: strings.Fields(line)} }
func cells(line string) everyForm { return everyForm{words: strings.Fields(line), cells: true} }

func order(line string) everyForm { return everyForm{words: strings.Fields(line), order: true} }

func forms(some ...everyForm) []everyForm { return some }

// The holes: «a» «b» rows of two records of S, «i» «j» the first and last of some
// that stand together, «top» «end» of all, «foot» a row below; [price] a column.
// «S» is the sheet's name. In a form about T or U the records are theirs. ~ is a
// blank within a word.
var everyForms = map[string][]everyForm{
	"set": forms(cells("set «S»![note]«a» hey"), cells("set «S»![free]«i»:[free]«j» 5"), form("set «S»![free]«a» =[price]«a»*2"),
		cells("set «S»![note]«r» =[price]«r»*[qty]«r»"), form("set «S»![note]«foot» =SUM([price]«top»:[price]«end»)"),
		form("set «S»![aside]«a» =SUM([price]«top»:[price]«end»)"), form("set «S»![free]«a» =«S»![price]«b»"), form("set Z!A1 =«S»![price]«a»"),
		form("set Z!B2 =«S»!$[price]$«a»+1"), form("set «S»![qty]«foot» =[price]«a»"), form("set «S»![qty]«foot» =SUM([price]«i»:[price]«j»)"),
		form("set «S»![note]«a» hey «S»![note]«b» you"), order("set Z!A1 =INDEX(«S»![price]«top»:[price]«end»,2)"),
		form("set Z!A1 =VLOOKUP(\"«A»\",«S»!A«top»:[qty]«end»,2,FALSE)"), form("set Z!C3 =SUM(«S»!«a»:«a»)"),
		form("set Z!D1 =SUM(Highs)"), order("set Z!D2 =OFFSET(«S»!A1,2,1)"), form("set Z!F1 =GROUPBY(«S»![note]«top»:[note]«end»,«S»![price]«top»:[price]«end»,SUM)"),
		form("set Z!F1 =SUM(MAP(«S»![price]«top»:[price]«end»,LAMBDA(x,x*2)))"), cells("set «S»![free]«r» =LET(x,[price]«r»,x*2)"), order("set Z!F1 =HLOOKUP(\"price\",«S»!A«head»:[qty]«end»,3,FALSE)"),
		form("set Z!F1 =INDEX(«S»![price]«top»:[price]«end»,MATCH(\"«A»\",«S»!A«top»:A«end»,0))"), order("set Z!F1 =INDEX(«S»![price]«top»:[price]«end»,MATCH(\"«A»\",«S»!A«top»:A«end»,0)+1)"),
		cells("set «S»![gap]«a» 7"), cells("set «S»![far]«i»:[far]«j» 7"),
		cells("set «S»![gap]«r» =[price]«r»*[qty]«r»"), cells("set «S»![aside]«r» =[price]«r»*[qty]«r»"), cells("set «S»![free]«r» =[price]«r»+1"),
		cells("set «S»![gap]«i»:[gap]«j» 5"), cells("set «S»![aside]«i»:[aside]«j» 5"), form("set «S»![free]«a» =[aside]«b»")),
	"write": forms(everyForm{words: []string{"write", "«S»![note]«a»"}, input: "wrote\n"}, everyForm{words: []string{"write", "«S»![qty]«a»"}, input: "=[price]«a»*3\n"},
		everyForm{words: []string{"write", "«S»", "--append"}, input: "name\tprice\tqty\ngnu\t15\t2\n"},
		everyForm{words: []string{"write", "Deals", "--append"}, input: "deal\tcut\nxis\t5\n"}, everyForm{words: []string{"write", "T!A1:[high]«t.end»", "--append"}, input: "rates\tlow\nwar\t5\n"},
		everyForm{words: []string{"write", "Z!A1"}, input: "x\ty\n1\t=«S»![price]«top»\n"}, everyForm{words: []string{"write", "Z!A1"}, input: "x\n=SUM(«S»![price]«top»:[price]«end»)\n"}),
	"clear": forms(cells("clear «S»![price]«i»:[qty]«j»"), cells("clear «S»![qty]«a» --all"), cells("clear «S»![rate]«i»:[rate]«j» --format")),
	"copy": forms(form("copy «S»![price]«a» «S»![free]«a»"), form("copy «S»!A«a»:[qty]«a» Z!B2"), cells("copy «S»![price]«i»:[price]«j» «S»![note]«i»"),
		form("copy «S»![price]«a» «S»![note]«b»"), form("copy «S»!A«a»:[qty]«a» «S»!A«b» --look"), form("copy «S»![price]«a»:[qty]«a» «S»![gap]«a»"),
		cells("copy «S»!A«i»:[qty]«j» Z!A«n»"), form("copy «S»![price]«foot» «S»![qty]«foot»")),
	"move": forms(form("move «S»![price]«a» «S»![note]«a»"), form("move «S»![price]«a»:[qty]«a» «S»![note]«a»"), form("move «S»![price]«a»:[qty]«a» «S»![gap]«a»"),
		form("move «S»!A«a»:[qty]«a» «S»!A«under»"), form("move «S»!A«a»:[note]«a» Z!A1"), form("move «S»![price]«a» «S»![price]«b»"),
		form("move «S»![rate]«top»:[rate]«end» «S»![note]«top»"), form("move «S»!A«i»:[note]«j» Z!B2"), form("move «S»![price]«foot» «S»![rate]«foot»")),
	"sort": forms(form("sort «S»!A«top»:[note]«end» [price]"), form("sort «S»!A«top»:[note]«end» [qty]:desc [price]"), form("sort «S»!A«i»:[note]«j» [price]:desc"),
		form("sort T!A«t.top»:[high]«t.end» [low]"), form("sort Deals net"), form("sort Deals cut:desc"), form("sort «S»!A«top»:[note]«end» A --language sv"), form("sort «S»!A«top»:[note]«end» A")),
	"style": forms(cells("style «S»!A«a»:[qty]«a» fill=#12AB34"), cells("style «S»![price]«i»:[price]«j» bold"), cells("style «S»!«a»:«a» italic"),
		cells("style «S»![price]«i»:[price]«j» format=0.00"), form("style «S»![price]«b» fill=#FF0000")),
	"cond": forms(form("cond «S»![price]«a» >~3 fill=#12AB34"), cells("cond «S»![price]«r» =[qty]«r»>1 fill=#12AB34"), form("cond «S»![price]«top»:[price]«end» top~3 bold"),
		form("cond «S»![rate]«a»:[note]«a» =[price]«b»>1 fill=#12AB34"), cells("cond «S»![rate]«i»:[rate]«j» >~3 bold"), cells("cond «S»![aside]«r» =[price]«r»>20 fill=#12AB34"), form("cond «S»![price]«i»:[price]«j» top~1 bold"),
		form("cond «S»![qty]«top»:[qty]«end» --clear")),
	"validate": forms(cells("validate «S»![qty]«a» whole 1..9"), form("validate «S»![note]«a» list =«S»!$[price]$«top»:$[price]$«end»"), form("validate «S»![note]«a» list =«S»!$[price]$«i»:$[price]$«j»"),
		cells("validate «S»![rate]«r» formula =[rate]«r»>[qty]«r»"), form("validate T![high]«t.top»:[high]«t.end» --clear")),
	"note": forms(cells("note «S»![price]«a» look"), form("note «S»![price]«foot» sum")),
	"link": forms(cells("link «S»![note]«a» https://example.com"), form("link Z!A1 #«S»!A«a»"), form("link «S»![note]«a» #T!A«t.a»"), form("link Z!A1 #«S»!A«a»:[qty]«a»")),
	"name": forms(form("name «S»!A«a»:[qty]«a» Top"), form("name «S»![price]«a» One"), form("name «S»![price]«top»:[price]«end» Prices"), form("name «S»![price]«i»:[price]«j» Some"),
		form("name --rename Highs Tops"), form("name «S»![gap]«a» Gap"), form("name Deals[net] Nets"), form("name «S»![price]«foot» Sum")),
	"replace": forms(cells("replace e EE «S»!A«i»:[note]«j»"), form("replace «A» Changed «S»"), order("replace 1 9 «S» --limit 1"), form("replace SUM MAX «S» --formulas")),
	"fill": forms(form("fill «S»![price]«a»:[rate]«a» 1 2"), form("fill «S»![qty]«a»:[note]«a» =[price]«a»*2"), form("fill «S»![price]«a»:[qty]«a» --count 4 --right"),
		form("fill «S»![price]«a» Mon --until Wed --right"), form("fill «S»![free]«top»:[free]«end» 1 2"), form("fill «S»![note]«i»:[note]«j» Jan"), form("fill «S»![free]«i»:[free]«j» =[price]«i»*2"),
		form("fill «S»![far]«top» Mon --count 4"), form("fill T![low]«t.top»:[low]«t.end» 1 3"), form("fill T![tfree]«t.top»:[tfree]«t.end» =[low]«t.top»*2"),
		form("fill U!A«u.top»:[cut]«u.top» --count 7"), form("fill Deals[cut] 5 7"), form("fill Z!A1 2026-01-31 --step month --count 4"), form("fill Z!A1 =«S»![price]«top» --count 3")),
	"filter": forms(form("filter «S»!A«head»:[note]«end» price~>~3"), form("filter «S»!A«head»:[note]«end» [price]~>~3 qty~>~1"), form("filter «S»!A«head»:[note]«end» price~top~2"),
		form("filter «S»!A«head»:[note]«end»"), form("filter «S»!A«head»:[note]«end» name~=~«A» price~([price])~<~99"), form("filter Deals net~>~5"), form("filter Deals [cut]~not~blank"), form("filter T low~>~1"),
		form("filter T [high]~>~2 --replace"), form("filter «S»!A«top» [qty]~>~1"), form("filter T --reapply")),
	"fmt": forms(form("fmt --sheet T"), form("fmt --sheet U"), form("fmt --sheet T --as low=number"), form("fmt --sheet T --as B=number")),
	"view": forms(form("view «S» --freeze «head»"), form("view «S» --freeze «a»"), form("view «S» --freeze [price]«top»"), form("view «S» --hide «a»:«a»"), form("view «S» --hide [qty]:[qty]"),
		form("view «S» --hide «i»:«j»"), form("view «S» --filter A«head»:[note]«end»"), form("view «S» --show «a»:«a»"), form("view T --zoom 80 --tab red")),
	"read": forms(form("read «S»!A«top»:[note]«end»"), form("read «S»!A«a»:[note]«a»"), form("read «S»")), "peek": forms(form("peek «S»"), form("peek «S»!A«i»:[qty]«j»")),
	"render":       forms(form("render «S» -o x.html"), form("render «S» -o x.html --replace"), form("render «S»!A«a»:[qty]«a» --max-rows 9 -o x.html")),
	"rows insert":  forms(form("rows insert «S»!«a»"), form("rows insert «S»!«foot»"), form("rows insert «S»!«b» -n 2"), form("rows insert T!«t.a»")),
	"rows delete":  forms(cells("rows delete «S»!«a»"), form("rows delete T!«t.a»"), form("rows delete «S»!«foot»"), cells("rows delete «S»!«i»:«j»")),
	"cols insert":  forms(form("cols insert «S»![qty]"), form("cols insert «S»![rate] -n 2"), form("cols insert Deals[Half] =[@net]/2"), form("cols insert T![low]")),
	"cols delete":  forms(form("cols delete «S»![rate]"), form("cols delete «S»![note]:[gap]")),
	"rows group":   forms(form("rows group «S»!«i»:«j»"), form("rows group «S»!«top»:«end» --fold"), form("rows group «S»!«a»:«a»")),
	"rows ungroup": forms(form("rows ungroup T!«t.top»:«t.end»"), form("rows ungroup T!«t.a»")), "rows fold": forms(form("rows fold T!«t.top»:«t.end»")),
	"rows unfold": forms(form("rows unfold T!«t.top»:«t.end»")), "cols group": forms(form("cols group «S»![qty]:[rate]")), "cols ungroup": forms(form("cols ungroup T![low]:[high]")),
	"cols fold": forms(form("cols fold T![low]:[high]")), "cols unfold": forms(form("cols unfold T![low]:[high]")),
	"sheet add": forms(form("sheet add New"), form("sheet add New --before T"), form("sheet add New --after «S»")), "sheet rename": forms(form("sheet rename «S» Goods"), form("sheet rename Z Zz")),
	"sheet copy": forms(form("sheet copy «S» Twin"), form("sheet copy T Twin")), "sheet delete": forms(form("sheet delete Z")),
	"sheet move": forms(form("sheet move T --first"), form("sheet move «S» --after U")), "sheet hide": forms(form("sheet hide T")), "sheet show": forms(form("sheet show T")),
	"sheet redate": forms(form("sheet redate T --months 1")),
	"chart add": forms(form("chart add «S»!A«head»:[price]«end» --at [far]«top» --type bar"), form("chart add «S»!A«i»:[price]«j» --at [far]«foot» --type bar"),
		form("chart add «S»!A«a»:[qty]«a» --at [far]«foot» --type bar"), form("chart add T!A1:[high]«t.end» --y [high] --type line"),
		form("chart add «S»!A«head»:[rate]«end» --x name --y [price] --against [rate] --focus «A» --subtitle Kronor --at [far]«top» --type bar"),
		form("chart add «S»!A«head»:[rate]«end» --y price --against rate --title «A»~leads --at [far]«top»")),
	"chart set": forms(form("chart set T!«F»2 --title Other"), form("chart set «S»!«K»3 --title Other"), form("chart set T!«F»2 --x T!A«t.top»:A«t.end» --y T![high]«t.top»:[high]«t.end»"),
		form("chart set T!«F»2 --x A«t.top»:A«t.end» --y [high]«t.top»:[high]«t.end»"), form("chart set T!«F»2 --y high"), form("chart set T!«F»2 --add [high]"), form("chart set T!«F»2 --y [high]"),
		form("chart set «S»!«K»3 --focus «A»"), form("chart set «S»!«K»3 --against rate --subtitle Kronor"), form("chart set «S»!«K»3 --y [rate]«top»:[rate]«end»"),
		form("chart set «S»!«K»3 --y price,[rate]«top»:[rate]«end» --against rate"), form("chart set «S»!«K»3 --house --title «A»~leads"), form("chart set T!«F»2 --type column --through «t.end»")),
	"chart delete": forms(form("chart delete T!«F»2"), form("chart delete «S»!«K»3")), "chart list": forms(form("chart list T")),
	"table add":    forms(form("table add «S»!A«head»:[note]«end» Goods"), form("table add «S»!A«i»:[note]«j» Goods --no-header")),
	"table resize": forms(form("table resize Deals U!A1:[cut]«u.upto»"), form("table resize Deals U!A1:[ufree]«u.end»")), "table rename": forms(form("table rename Deals Sales")),
	"table total": forms(form("table total Deals net=sum")), "table style": forms(form("table style Deals TableStyleMedium2")), "table remove": forms(form("table remove Deals")),
	"check": forms(form("check"), form("check «S»![price]«a»"), form("check --against other.xlsx --receipt report.md --replace")), "lint": forms(form("lint --sheet «S»")), "info": forms(form("info")), "find": forms(form("find «A» --sheet «S»")), "diff": forms(form("diff other.xlsx")), "agent-docs": forms(form("agent-docs sort")), "functions": forms(form("functions sum")),
	"query": forms(form("query SELECT~name,price~FROM~\"«S»\"~ORDER~BY~price --into Q"), form("query SELECT~*~FROM~Deals~ORDER~BY~net --into Z!D1"), form("query SELECT~*~FROM~Deals~ORDER~BY~net --into Z!D1 --leave-out-unknown"), order("query SELECT~_row~FROM~Deals --into Q"),
		form("query SELECT~*~FROM~x --table x=T!A1:[high]«t.end» --into Q"), form("query SELECT~d.name,o.*~FROM~Deals~d,other.S~o --with other.xlsx --into Q")),
	// Those whose words do not tell: made again only where nothing moved.
	"do": forms(everyForm{words: []string{"do"}, input: "set S!C3 1\n"}), "script": forms(everyForm{words: []string{"script"}, input: "workbook.getWorksheet('S').getRange('C3').setValue(1)"},
		everyForm{words: []string{"script"}, input: "workbook.getTable('Deals').deleteRowsAt(1, 1)"}, everyForm{words: []string{"script"}, input: "workbook.getTable('Deals').addRow(-1, ['xis', 5, 1])"}),
	"convert": forms(form("convert out.csv"), form("convert out.csv --sheet «S»"), form("convert out.csv --replace")),
}

// An everyPick is what the holes of a form stand for: records by name.
type everyPick struct {
	a, b string
	some []string // stand together where the change was made
	t, u []string // two of each of the other sheets
	n    int      // which of some it is, where they are said one by one
	// all are those of a sheet that there were: "top" is the first, and "end" the last
	all map[string][]string
}

// An everyPlace is where things are in one workbook.
type everyPlace struct {
	w              *sheets.Workbook
	s              string         // the sheet called S to begin with
	rows           map[string]int // of every name, on any sheet
	cols           map[string]string
	top, end, head map[string]int // of S, T, U: the first and last record, and the header
}

var everyNames = map[string][]string{"s": {"dun", "ash", "cob", "elm", "bay", "fir"}, "t": {"toe", "rim", "sap", "ugh"}, "u": {"wax", "yew", "zip", "vow"}}

func placeOf(w *sheets.Workbook) *everyPlace {
	p := &everyPlace{w: w, rows: map[string]int{}, cols: map[string]string{}, top: map[string]int{}, end: map[string]int{}, head: map[string]int{}}
	marks := map[string]bool{"price": true, "low": true, "net": true}
	for _, sheet := range w.Sheets() {
		if sheet == "Twin" || sheet == "Q" || sheet == "Z" || sheet == "Zz" {
			continue
		}
		u := w.Used(sheet)
		for r := 1; r <= u.Row2; r++ {
			for c := 1; c <= u.Col2; c++ {
				text := w.Cell(sheets.Place{Sheet: sheet, Row: r, Col: c}).String()
				switch {
				case text == "":
				case text == "marks" && marks[w.Cell(sheets.Place{Sheet: sheet, Row: r, Col: c + 1}).String()] || r == u.Row2 && c > 1:
					if text != "marks" && p.cols[text] == "" {
						p.cols[text] = jletters(c)
					}
				case c == 1 && p.rows[text] == 0:
					p.rows[text] = r
				}
			}
		}
		if p.rows["name"] > 0 && p.s == "" && w.Used(sheet).Row2 > 9 {
			p.s = sheet
		}
	}
	for on, names := range everyNames {
		head := map[string]string{"s": "name", "t": "rates", "u": "deal"}[on]
		p.head[on] = p.rows[head]
		p.top[on] = p.head[on] + 1
		for _, n := range names {
			p.end[on] = max(p.end[on], p.rows[n])
		}
	}
	return p
}

var everyHole = regexp.MustCompile(`«[^»]+»|\[[a-z]+\]`)

// fill fills in a form; false where a thing it names is not there, or some
// records that stood together do not.
func (p *everyPlace) fill(text string, pick everyPick, row string) (string, bool) {
	ok := true
	at := func(name string) int {
		if p.rows[name] == 0 {
			ok = false
		}
		return p.rows[name]
	}
	block := func(names []string) (int, int) {
		lo, hi := 1<<30, 0
		for _, n := range names {
			if p.rows[n] == 0 {
				ok = false
			}
			lo, hi = min(lo, p.rows[n]), max(hi, p.rows[n])
		}
		if hi-lo+1 != len(names) {
			ok = false
		}
		return lo, hi
	}
	out := everyHole.ReplaceAllStringFunc(text, func(h string) string {
		if h[0] == '[' {
			if c := p.cols[h[1:len(h)-1]]; c != "" {
				return c
			}
			ok = false
			return h
		}
		switch h = strings.Trim(h, "«»"); h {
		case "S":
			return p.s
		case "A":
			return pick.a
		case "F", "K":
			return h
		case "a":
			return strconv.Itoa(at(pick.a))
		case "b":
			return strconv.Itoa(at(pick.b))
		case "r":
			return strconv.Itoa(at(row))
		case "i", "j":
			lo, hi := block(pick.some)
			if h == "i" {
				return strconv.Itoa(lo)
			}
			return strconv.Itoa(hi)
		case "n":
			return strconv.Itoa(max(pick.n, 1))
		case "foot":
			return strconv.Itoa(at("foot"))
		case "under":
			// "foot" itself may be deleted. Count from the marker below it.
			return strconv.Itoa(at("last") + 5)
		case "t.a":
			return strconv.Itoa(at(pick.t[0]))
		case "u.upto": // the first few, as many as there are in u
			lo, hi := block(pick.u)
			ok = ok && lo == p.top["u"]
			return strconv.Itoa(hi)
		}
		on, h, two := strings.Cut(h, ".")
		if !two {
			on, h = "s", on
		}
		if h == "head" {
			return strconv.Itoa(p.head[on])
		}
		lo, hi := 1<<30, 0
		for _, n := range pick.all[on] {
			if at := p.rows[n]; at > 0 {
				lo, hi = min(lo, at), max(hi, at)
			}
		}
		if h == "top" {
			return strconv.Itoa(lo)
		}
		return strconv.Itoa(hi)
	})
	return strings.ReplaceAll(out, "~", " "), ok && p.s != ""
}

func (p *everyPlace) command(f everyForm, pick everyPick, row string) (sheets.Command, bool) {
	c, ok := sheets.Command{}, true
	for _, w := range f.words {
		// What stands in brackets of an Excel table is no hole.
		if strings.HasPrefix(w, "Deals[") || strings.HasPrefix(w, "=[@") {
			c.Words = append(c.Words, w)
			continue
		}
		x, there := p.fill(w, pick, row)
		c.Words, ok = append(c.Words, x), ok && there
	}
	if f.words[0] == "diff" || slices.Contains(f.words, "other.xlsx") { // with a workbook that comes along
		c.Files = map[string][]byte{"other.xlsx": everyFile()}
	}
	if f.input != "" {
		x, there := p.fill(f.input, pick, row)
		c.Input, ok = x, ok && there
	}
	return c, ok
}

// by gives a form as many times as it has records, for one said row by row.
func (p *everyPlace) by(f everyForm, pick everyPick, names []string) (out []sheets.Command, ok bool) {
	line := strings.Join(f.words, " ")
	each := strings.Contains(line, "«r»")
	if !f.cells || !each && !strings.Contains(line, "«i»") {
		c, ok := p.command(f, pick, pick.a)
		return []sheets.Command{c}, ok
	}
	at := map[string]int{}
	for i, n := range names {
		at[n] = i + 1
	}
	if names = slices.Clone(names); f.words[1] == "delete" { // from the last on, so that each still stands where it is said to
		slices.SortFunc(names, func(a, b string) int { return p.rows[b] - p.rows[a] })
	}
	for _, n := range names {
		if p.rows[n] == 0 { // it went, and what was given to it
			continue
		}
		one := pick
		one.some, one.n = []string{n}, at[n]
		c, ok := p.command(f, one, n)
		if !ok {
			return nil, false
		}
		out = append(out, c)
	}
	return out, len(out) > 0
}

// filled gives the command as a person would say it: a formula for all the rows is
// that of the first.
func (p *everyPlace) filled(f everyForm, pick everyPick) (sheets.Command, bool) {
	if !strings.Contains(strings.Join(f.words, " "), "«r»") {
		return p.command(f, pick, pick.a)
	}
	first := slices.Clone(f.words)
	for i, w := range first {
		if i > 0 && strings.HasPrefix(w, "«S»!") {
			_, ref, _ := strings.Cut(w, "!")
			w += ":" + strings.ReplaceAll(ref, "«r»", "«j»")
		}
		first[i] = strings.ReplaceAll(w, "«r»", "«i»")
	}
	return p.command(everyForm{words: first}, pick, "")
}

// everyState is all there is to see of a workbook, a line for each thing. What a
// rule or a dropdown covers is told cell by cell, as one may have come in pieces.
func everyState(w *sheets.Workbook, but ...string) map[string]string {
	out := map[string]string{"sheets": fmt.Sprint(w.Sheets())}
	if c, err := w.Run(sheets.Cmd("name", "--list")); err == nil {
		out["names"] = c.Said[0].Text
	}
	for _, s := range w.Sheets() {
		if slices.Contains(but, s) {
			continue
		}
		v, err := w.View(s)
		if err != nil {
			panic(err)
		}
		u := w.Used(s)
		for _, p := range jeach(sheets.Area{Sheet: s, Row1: 1, Col1: 1, Row2: u.Row2 + 3, Col2: u.Col2 + 3}) {
			if h := jholds(w.Cell(p)); h != "" {
				out[p.String()] = h
			}
			l := v.Look(p.Row, p.Col)
			if x := fmt.Sprint(l.Fill, l.Bold, l.Italic, l.NumberFormat); x != "falsefalse" && x != "falsefalseGeneral" {
				out[p.String()+" look"] = x
			}
		}
		for _, cond := range []bool{true, false} {
			for p, has := range jrulesOf(w, s, cond) {
				var texts []string
				for _, r := range has {
					texts = append(texts, r.text)
				}
				slices.Sort(texts)
				out[fmt.Sprint(p, " rules ", cond)] = strings.Join(texts, "; ")
			}
		}
		for _, n := range v.Notes {
			out[n.Place.String()+" note"] = n.Text
		}
		for _, l := range v.Links {
			out[l.Place.String()+" link"] = l.URL + l.To
		}
		for _, c := range v.Charts {
			out[fmt.Sprintf("%s chart at %d %d", s, c.Row, c.Col)] += fmt.Sprint(c.Type, c.Title, c.Series)
		}
		for _, x := range v.Tables {
			out[s+" table "+x.Name] = fmt.Sprint(x.Area, x.Totals, x.Columns, x.Style)
		}
		for i, lines := range [][]sheets.Lines{v.Rows, v.Cols} {
			for _, l := range lines {
				for n := l.From; n <= min(l.To, 60); n++ {
					if l.Hidden || l.Level > 0 || l.Folded {
						out[fmt.Sprint(s, " line ", i, " ", n)] = fmt.Sprint(l.Hidden, l.Level, l.Folded)
					}
				}
			}
		}
		if c, err := w.Run(sheets.Cmd("filter", s)); err == nil {
			out[s+" filter"] = c.Said[0].Text
		}
		out[s+" view"] = fmt.Sprint(v.State, v.TabColor, v.Zoom, v.FrozenRows, v.FrozenCols, v.Filter)
	}
	return out
}

func stateDiffers(want, got map[string]string) string {
	keys := maps.Clone(want)
	maps.Copy(keys, got)
	for _, k := range jsorted(keys) {
		if want[k] != got[k] {
			return fmt.Sprintf("%s: %q, should be %q", k, got[k], want[k])
		}
	}
	return ""
}

// An everyCase is changes of which the first is taken out from under the last.
type everyCase struct {
	name        string // the last one's
	first, last string
	made        string
	fault       string
	refused     string
	sorted      bool // rows were put in another order between the two worlds
	no          string
}

func everyTry(base *sheets.Workbook, r *rand.Rand, name string, early, late everyForm, middle bool) (c everyCase) {
	c.name = name
	pickOf := func(p *everyPlace) everyPick {
		var there []string
		for _, n := range everyNames["s"] {
			if p.rows[n] > 0 {
				there = append(there, n)
			}
		}
		slices.SortFunc(there, func(a, b string) int { return p.rows[a] - p.rows[b] })
		x := everyPick{all: map[string][]string{}}
		for on, names := range everyNames {
			for _, n := range names {
				if p.rows[n] > 0 {
					x.all[on] = append(x.all[on], n)
				}
			}
		}
		if len(there) < 3 {
			return x
		}
		at := r.Perm(len(there))
		x.a, x.b = there[at[0]], there[at[1]]
		i := r.Intn(len(there) - 1)
		x.some = there[i : i+2+r.Intn(len(there)-i-1)]
		x.t, x.u = slices.Clone(everyNames["t"]), slices.Clone(everyNames["u"])
		r.Shuffle(len(x.t), func(i, j int) { x.t[i], x.t[j] = x.t[j], x.t[i] })
		slices.SortFunc(x.u, func(a, b string) int { return p.rows[a] - p.rows[b] })
		x.u = x.u[:2+r.Intn(3)]
		return x
	}
	h := sheets.NewHistory(base)
	do := func(f everyForm) (everyPick, string, bool) {
		p := placeOf(h.Now())
		pick := pickOf(p)
		if pick.a == "" {
			c.no = "too few records"
			return pick, "", false
		}
		cmd, ok := p.filled(f, pick)
		if ok && f.bare {
			cmd, ok = unsaid(h.Now(), cmd)
		}
		if !ok {
			c.no = "what it names is not there"
			return pick, "", false
		}
		ch, err := h.Now().Run(cmd)
		if err != nil {
			c.no = err.Error()
			return pick, cmd.String(), false
		}
		if h, err = h.Then(ch); err != nil {
			panic(err)
		}
		return pick, cmd.String(), true
	}
	var ok bool
	if _, c.first, ok = do(early); !ok {
		return c
	}
	if middle {
		sorts := everyForms["sort"]
		_, line, ok := do(sorts[r.Intn(len(sorts))])
		if !ok {
			return c
		}
		c.first += "\n" + line
	}
	before := h
	pick, line, ok := do(late)
	if c.last = line; !ok {
		return c
	}
	from := placeOf(before.Now())
	out, err := before.Without(0)
	if err != nil {
		c.no = "the one between stands on it"
		return c
	}
	on := placeOf(out.Now())
	for _, names := range everyNames {
		for i, a := range names {
			for _, b := range names[:i] {
				if from.rows[a]*from.rows[b]*on.rows[a]*on.rows[b] > 0 && (from.rows[a] < from.rows[b]) != (on.rows[a] < on.rows[b]) {
					c.sorted = true
				}
			}
		}
	}
	again, err := h.Without(0)
	if err != nil {
		c.refused = err.Error()
		var at *sheets.Stands
		if !errors.As(err, &at) {
			c.fault = "refused, and it does not say by which: " + err.Error()
		}
		return c
	}
	changes := again.Changes()
	for _, x := range changes[len(changes)-1].Commands {
		c.made += x.String() + "\n"
	}
	if late.order && c.sorted {
		c.fault = "it was made again, and goes by the order of rows, which is another"
		return c
	}
	if onKept(before.Now(), late, line) {
		c.no = "it is about a cell that held something of its own, or joined to one"
		return c
	}
	if onMoved(c.first, line) {
		c.no = "it is about cells that were moved there, which have no name of their own"
		return c
	}
	names := pick.some
	cmds, ok := on.by(late, pick, names)
	if !ok {
		lo, hi := on.rows[names[0]], on.rows[names[0]]
		for _, n := range names {
			lo, hi = min(lo, on.rows[n]), max(hi, on.rows[n])
		}
		for n, row := range on.rows {
			if from.rows[n] == 0 && lo < row && row < hi && !late.cells {
				c.no = "a row came back among some that it takes as one, and is of them"
				return c
			}
		}
		c.fault = "it was made again, and what it was about is not there, or not together"
		return c
	}
	want, err := out.Now().Run(cmds...)
	if err != nil {
		c.fault = fmt.Sprintf("it was made again, and %v is refused there: %v", cmds, err)
		return c
	}
	should, is := everyState(want.After), everyState(again.Now())
	for name, row := range on.rows { // a rule goes on over a row that came back among its cells
		if row > 0 && from.rows[name] == 0 {
			for key := range is {
				if at, _, ok := strings.Cut(key, " rules "); ok && should[key] == "" {
					if p, _ := sheets.At(at); p.Row == row {
						delete(is, key)
					}
				}
			}
		}
	}
	if diff := stateDiffers(should, is); diff != "" {
		c.fault = fmt.Sprintf("%s\nby hand %v", diff, cmds)
	}
	return c
}

// onMoved tells whether a command names a place where cells were moved to: those are
// the cells that went there, and not of the column they stand in. judge_test.go
// follows them.
func onMoved(first, last string) bool {
	es, _ := sheets.Parse(first)
	ls, _ := sheets.Parse(last)
	for _, e := range es {
		if e.Words[0] != "move" {
			continue
		}
		src, _ := sheets.Over(e.Words[1])
		dst, ok := sheets.Over(e.Words[2])
		dst.Row2, dst.Col2 = dst.Row1+src.Row2-src.Row1, dst.Col1+src.Col2-src.Col1
		for _, l := range ls {
			for _, w := range l.Words[1:] {
				a, is := sheets.Over(w)
				if ok && is && a.Sheet == dst.Sheet && a.Row1 <= dst.Row2 && a.Row2 >= dst.Row1 && a.Col1 <= dst.Col2 && a.Col2 >= dst.Col1 {
					return true
				}
			}
		}
	}
	return false
}

// TestJudgeEvery has every command there is made again after others were taken out,
// and taken out from under others: SEED=n for others.
func TestJudgeEvery(t *testing.T) {
	seed := int64(1)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	z, err := everyBook(t).Run(sheets.Cmd("sheet", "add", "Z"))
	if err != nil {
		t.Fatal(err)
	}
	base := z.After
	base.Ready()
	busy := occupied(t, base)
	busy.Ready()
	defer debug.SetGCPercent(debug.SetGCPercent(400)) // small books, many of them
	known := map[string]cli.Known{}
	for _, c := range cli.Commands() {
		known[c.Name] = c
		if len(everyForms[c.Name]) == 0 {
			t.Errorf("%s: the judge has no form of it, and cannot judge it", c.Name)
		}
	}
	each := 16 // EACH=60 for more
	if n, err := strconv.Atoi(os.Getenv("EACH")); err == nil {
		each = n
	}
	if sheets.RaceSlow > 1 {
		each = 2 // it looks for what runs at once: the plain run has them all
	}
	type tally struct{ again, sorted, refused, no int }
	names := jsorted(known)
	of := map[string]*tally{}
	first := map[string]int{}
	results := make([][]everyCase, len(names))
	t.Run("commands", func(t *testing.T) {
		for i, name := range names {
			t.Run(name, func(t *testing.T) {
				t.Parallel()
				lates := everyForms[name]
				for k := 0; k < each*len(lates)/3+each/2; k++ {
					r := rand.New(rand.NewSource(seed*1_000_003 + int64(i*10_000+k)))
					early := everyForms["sort"][r.Intn(len(everyForms["sort"]))]
					if k%3 > 0 { // any there is
						some := everyForms[names[r.Intn(len(names))]]
						early = some[r.Intn(len(some))]
					}
					if late := lates[k%len(lates)]; late.bare {
						early = toFront[r.Intn(len(toFront))]
					}
					on, middle := base, k%3 == 2
					if k/len(lates)%2 == 1 && !lates[k%len(lates)].bare {
						if on = busy; middle { // a line in or out, and a sort
							lines := slices.Concat(everyForms["rows insert"], everyForms["rows delete"])
							early = lines[r.Intn(len(lines))]
						}
					}
					results[i] = append(results[i], everyTry(on, r, name, early, lates[k%len(lates)], middle))
				}
			})
		}
	})
	faults := map[string]everyCase{}
	for i, name := range names {
		n := &tally{}
		of[name] = n
		for _, c := range results[i] {
			switch {
			case c.no != "":
				n.no++
				continue
			case c.fault != "":
				key := name + " after " + strings.Join(strings.Fields(c.first)[:1], "")
				if old, ok := faults[key]; !ok || len(c.first+c.last) < len(old.first+old.last) {
					faults[key] = c
				}
			case c.refused != "":
				n.refused++
			default:
				n.again++
				if c.sorted {
					n.sorted++
				}
			}
			for _, k := range names {
				if strings.HasPrefix(c.first+" ", k+" ") {
					first[k]++
				}
			}
		}
	}
	for i, name := range names {
		n := of[name]
		why := map[string]int{}
		for _, c := range results[i] {
			why[c.no+c.refused]++
		}
		if n.again == 0 || os.Getenv("WHY") != "" {
			for _, k := range jsorted(why) {
				t.Logf("%s: %d times %q", name, why[k], k)
			}
		}
		t.Logf("%-13s made again %3d, over a sort %3d; refused %3d; no case %3d; under others %3d", name, n.again, n.sorted, n.refused, n.no, first[name])
		if sheets.RaceSlow > 1 {
			continue
		}
		switch {
		case known[name].Led && n.sorted == 0:
			t.Errorf("%s is never made again over rows in another order: refused every time", name)
		case !known[name].Led && n.sorted > 0:
			t.Errorf("%s is made again over rows in another order, though its words do not tell what it is about", name)
		}
		if first[name] == 0 {
			t.Errorf("%s is never the change taken out", name)
		}
	}
	for _, k := range jsorted(faults) {
		c := faults[k]
		t.Errorf("%s (SEED=%d)\ntaken out: %s\nmade again: %s\nas %s%s", k, seed, strings.ReplaceAll(c.first, "\n", "\nthen "), c.last, c.made, c.fault)
	}
}

// The blank destination below the records must still be below them
// when a deletion takes out the footer before the sort.
func TestJudgeMoveBelow(t *testing.T) {
	base := everyBook(t)
	for _, drop := range []bool{false, true} {
		cmds := []sheets.Command{sheets.Cmd("sort", "S!A2:E7", "B")}
		want := "S!A16"
		if drop {
			cmds = append([]sheets.Command{sheets.Cmd("rows", "delete", "S!10")}, cmds...)
			want = "S!A15"
		}
		c, err := base.Run(cmds...)
		if err != nil {
			t.Fatal(err)
		}
		p := placeOf(c.After)
		if _, ok := p.fill("«foot»", everyPick{}, ""); ok == drop {
			t.Errorf("footer found: %t after %v", ok, cmds)
		}
		got, ok := p.filled(form("move «S»!A«a»:[qty]«a» «S»!A«under»"), everyPick{a: "bay"})
		if !ok || !slices.Equal(got.Words, []string{"move", "S!A3:C3", want}) {
			t.Errorf("after %v: %s, want move S!A3:C3 %s", cmds, got, want)
		}
	}
}
