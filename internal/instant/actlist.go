package main

import (
	"fmt"
	"strings"

	"github.com/eemax/sheets"
)

// An act is something a hand does to a workbook: commands run as one change. They are
// written as in a script of `sheets do`, with these words for what depends on the book:
//
//	{mid} a row in the middle, {mid+19} one 19 below; {end} the last row, {end+5} below it
//	{list} the rows as a sort or a filter names them: the sheet, or its Excel table
//	{all} the same rows as a range
type act struct {
	name string
	do   string
	// input is what the command, a single one, reads.
	input string
	// first is done before the clock starts: what the act needs to be there.
	first string
	// kind is the only kind of book the act can be tried on ("" for each), and way the only way.
	kind, way string
}

// setCell is the act the others are held against.
const setCell = "set a cell"

var acts = []act{
	{name: setCell, do: "set Products!G{mid} 12"},
	{name: "set a cell to a text", do: "set Products!B{mid} 'Something new'"},
	{name: "set 20 cells", do: "set" + pairs(20, 1, 7)},
	{name: "set a formula", do: "set Products!M{mid} =G{mid}*2"},
	{name: "set a column of formulas", do: "set Products!M2:M{end} =G2*2"},
	{name: "set a dynamic array", do: "set Products!N1 =UNIQUE(C2:C{end})"},
	{name: "paste 20 x 12, set", do: "set" + pairs(20, 12, 1)},
	{name: "paste 20 x 12, write", do: "write Products!A{mid}", input: block(20, 12)},
	{name: "write, 20 rows appended", do: "write {list} --append", input: strings.Join(heads[:11], "\t") + "\n" + block(20, 11)},

	{name: "clear 20 x 4", do: "clear Products!D{mid}:G{mid+19}"},
	{name: "clear a column", do: "clear Products!C:C"},
	{name: "clear a column under its head", do: "clear Products!C2:C{end}"},
	{name: "clear a column's look", do: "clear Products!I:I --format"},
	{name: "clear all of 20 x 4", do: "clear Products!D{mid}:G{mid+19} --all"},
	{name: "copy 20 x 4", do: "copy Products!D{mid}:G{mid+19} Products!U{mid}"},
	{name: "copy a column", do: "copy Products!C:C Products!N1"},
	{name: "copy the values of 20 x 4", do: "copy Products!D{mid}:G{mid+19} Products!U{mid} --values"},
	{name: "copy the look of 20 x 4", do: "copy Products!H{mid}:K{mid+19} Products!D{mid} --look"},
	{name: "move 20 x 4", do: "move Products!D{mid}:G{mid+19} Products!U{mid}"},
	{name: "move 20 x 4, beside a table", do: "move Products!U{mid}:X{mid+19} Products!AA{mid}", first: "copy Products!D{mid}:G{mid+19} Products!U{mid}", kind: "rich"},
	{name: "move a column", do: "move Products!C:C Products!N1"},

	{name: "rows insert, 1", do: "rows insert Products!{mid}"},
	{name: "rows insert, 20", do: "rows insert Products!{mid} -n 20"},
	{name: "rows delete, 1", do: "rows delete Products!{mid}"},
	{name: "rows delete, 20", do: "rows delete Products!{mid}:{mid+19}"},
	{name: "cols insert", do: "cols insert Products!E"},
	{name: "cols delete", do: "cols delete Products!E"},
	{name: "cols insert, of a table", do: "cols insert Goods[Half] =[@Units]/2", kind: "rich"},
	{name: "cols delete, of a table", do: "cols delete Goods[Size]", kind: "rich"},
	{name: "rows group", do: "rows group Products!{mid}:{mid+19}"},
	{name: "rows ungroup", do: "rows ungroup Products!{end+5}:{end+9}", kind: "rich"},
	{name: "rows fold", do: "rows fold Products!{end+5}:{end+9}", kind: "rich"},
	{name: "rows unfold", do: "rows unfold Products!{end+15}:{end+19}", kind: "rich"},
	{name: "cols group", do: "cols group Products!E:F"},
	{name: "cols ungroup", do: "cols ungroup Products!J:K", kind: "rich"},
	{name: "cols fold", do: "cols fold Products!J:K", kind: "rich"},
	{name: "cols unfold", do: "cols unfold Products!X:Y", kind: "rich"},

	{name: "style a cell bold", do: "style Products!B{mid} bold"},
	{name: "style a cell's fill", do: "style Products!B{mid} fill=#FFEE99"},
	{name: "style a row bold", do: "style Products!{mid}:{mid} bold"},
	{name: "style a row's fill", do: "style Products!{mid}:{mid} fill=#FFEE99"},
	{name: "style a column bold", do: "style Products!C:C bold"},
	{name: "style a column's fill", do: "style Products!C:C fill=#FFEE99"},
	{name: "style a column's format", do: "style Products!G:G format=0.0"},
	{name: "style 30 cells here and there", do: scattered(30, "bold fill=#FFEE99")},
	{name: "style borders of 20 x 4", do: "style Products!D{mid}:G{mid+19} border=all"},
	{name: "width of a column", do: "style Products!C:C width=30"},
	{name: "height of a row", do: "style Products!{mid}:{mid} height=30"},
	{name: "fmt", do: "fmt --sheet Products"},

	{name: "view, freeze", do: "view Products --freeze B2"},
	{name: "view, gridlines off", do: "view Products --gridlines off"},
	{name: "view, zoom", do: "view Products --zoom 120"},
	{name: "view, tab colour", do: "view Products --tab red"},
	{name: "view, hide a row", do: "view Products --hide {mid}:{mid}"},
	{name: "view, hide a column", do: "view Products --hide E:E"},
	{name: "view, show a row", do: "view Products --show {end+25}:{end+25}", kind: "rich"},
	{name: "view, show a column", do: "view Products --show V:V", kind: "rich"},
	{name: "view, filter buttons", do: "view Products --filter A1:L{end}", kind: "plain"},

	{name: "note", do: "note Products!C{mid} 'Ask about this one'"},
	{name: "note, taken away", do: "note Products!B5 ''", kind: "rich"},
	{name: "link", do: "link Products!B{mid} https://example.com"},
	{name: "name a range", do: "name Products!H2:H{end} Costs"},
	{name: "name, another name", do: "name --rename Amounts Sums", kind: "rich"},
	{name: "name, deleted", do: "name --delete Amounts", kind: "rich"},

	{name: "sort by one key", do: "sort {list} Price"},
	{name: "sort by two keys", do: "sort {list} Group Price:desc"},
	{name: "filter", do: "filter {list} 'Group = Birch'"},
	{name: "filter, a second condition", do: "filter {list} 'Units > 500'", first: "filter {list} 'Group = Birch'"},
	{name: "filter, applied again", do: "filter {list} --reapply", first: "filter {list} 'Group = Birch'\nset Products!C2:C40 Birch"},
	{name: "filter, cleared", do: "filter {list} --clear", first: "filter {list} 'Group = Birch'"},
	{name: "filter, off", do: "filter {list} --off", first: "filter {list} 'Group = Birch'"},

	{name: "cond on a column", do: "cond Products!H2:H{end} '> 150' fill=#FFDDDD"},
	{name: "cond, a formula on all", do: `cond Products!A2:L{end} '=$F2="Late"' fill=lightyellow`},
	{name: "cond, cleared of 20 x 4", do: "cond Products!F{mid}:I{mid+19} --clear", kind: "rich"},
	{name: "validate a column", do: "validate Products!F2:F{end} list Open,Done,Late,Held"},
	{name: "validate, cleared", do: "validate Products!E2:E{end} --clear", kind: "rich"},

	{name: "fill a column's series", do: "fill Products!M2:M{end} 1 2"},
	{name: "fill a column's formula", do: "fill Products!M2:M{end} =G2*2"},
	{name: "fill 20 cells", do: "fill Products!M{mid}:M{mid+19} 1 2"},
	{name: "replace in a column", do: "replace Navy Marine Products!D2:D{end}"},
	{name: "replace in the sheet", do: "replace 'check 5' 'seen 5' Products --exact", kind: "plain"},
	{name: "replace in a formula", do: "replace G{mid}* I{mid}* Products!L{mid} --formulas", kind: "rich"},

	{name: "table add", do: "table add {all} Goods", kind: "plain"},
	{name: "table resize", do: "table resize Goods A1:M{end+2}", kind: "rich"},
	{name: "table rename", do: "table rename Goods Stock", kind: "rich"},
	{name: "table total", do: "table total Goods Units=sum", kind: "rich"},
	{name: "table style", do: "table style Goods TableStyleMedium4", kind: "rich"},
	{name: "table remove", do: "table remove Goods", kind: "rich"},
	{name: "chart add", do: "chart add Products!B1:H21 --x Name --y Cost --type bar --at Products!P40"},
	{name: "chart set", do: "chart set Products!P2 --title Other", kind: "rich"},
	{name: "chart delete", do: "chart delete Products!P2", kind: "rich"},

	{name: "sheet add", do: "sheet add New"},
	{name: "sheet rename", do: "sheet rename Products Wares"},
	{name: "sheet copy", do: "sheet copy Products Twin"},
	{name: "sheet move", do: "sheet move Other --first", kind: "rich"},
	{name: "sheet hide", do: "sheet hide Other", kind: "rich"},
	{name: "sheet show", do: "sheet show Old", kind: "rich"},
	{name: "sheet delete", do: "sheet delete Old", kind: "rich"},
	{name: "sheet redate", do: "sheet redate Products --months 1", kind: "rich"},

	{name: "query into a sheet", do: "query 'SELECT \"Group\", SUM(Units) AS Units FROM {list} GROUP BY 1' --into Sums"},
	{name: "do, a row put in and filled", do: "do", input: "rows insert Products!{mid}\nset Products!A{mid} P-1 Products!G{mid} 5\nstyle Products!A{mid} bold\n"},
	{name: "script, a cell", do: "script", input: "workbook.getWorksheet('Products').getRange('G{mid}').setValue(12)"},
	{name: "check --fix", do: "check --fix --fail-on never"},
	{name: "undo", do: "undo", first: "set Products!G{mid} 12", way: "file"},
}

// notActs are the commands that change no workbook.
var notActs = []string{"read", "peek", "render", "info", "find", "lint", "diff", "help", "agent-docs", "chart list", "convert", "functions", "skill", "completion", "update", "version"}

// richWith makes the rich book of one with a formula in every row: an Excel table
// with its buttons, a chart, notes, rules, a dropdown, groups, names, and two small
// sheets, one of which reads the large one.
const richWith = `table add {all} Goods
chart add Products!B1:H21 --x Name --y Cost --type bar --at Products!P2
note Products!B5 'Ask about this one'
note Products!G{mid} 'Counted twice'
note Products!K{end} 'The last one'
cond Products!G2:G{end} '> 900' bold
cond Products!A2:L{end} '=$F2="Held"' fill=lightyellow
cond Products!I2:I{end} bars
validate Products!E2:E{end} list XS,S,M,L,XL
validate Products!K2:K{end} date between 2026-03-01 and 2026-03-31
name Products!L2:L{end} Amounts
set Other!A1 Units Other!B1 =SUM(Goods[Units]) Other!A2 Dearest Other!B2 =MAX(Products!I2:I{end})
sheet add Old
sheet hide Old
rows group Products!{end+5}:{end+9}
rows group Products!{end+15}:{end+19} --fold
cols group Products!J:K
cols group Products!X:Y --fold
view Products --hide {end+25}:{end+25} --hide V:V
`

// richRow is a row of the rich book: the last column is units by cost, its result stored.
func richRow(i int) []cell {
	c := product(i)
	c[11] = cell{num: c[6].num * c[7].num, formula: fmt.Sprintf("G%d*H%d", i+2, i+2)}
	return c
}

// pairs are the words of a set of rows by cols cells from the middle row on, the first
// in the column first.
func pairs(rows, cols, first int) string {
	var b strings.Builder
	for r := range rows {
		for c, v := range pasted(r)[first-1 : first-1+cols] {
			fmt.Fprintf(&b, " Products!%c{mid+%d} '%s'", 'A'+first-1+c, r, v)
		}
	}
	return b.String()
}

// block is rows of some cells to paste.
func block(rows, cols int) string {
	var b strings.Builder
	for r := range rows {
		b.WriteString(strings.Join(pasted(r)[:cols], "\t") + "\n")
	}
	return b.String()
}

func pasted(r int) []string {
	n := fmt.Sprint(r + 1)
	return []string{"N-" + n, "Pasted " + n, "Birch", "Navy", "M", "Open", n, n + ".5", n + ".25", "0.5", "2026-01-02", "7" + n}
}

// scattered styles n cells apart from each other, each with a command of its own.
func scattered(n int, look string) string {
	var b strings.Builder
	for i := range n {
		fmt.Fprintf(&b, "style Products!%c{mid+%d} %s\n", 'A'+i*5%11, i*37%1000/10, look)
	}
	return b.String()
}

// fillIn puts a book's own rows and names in the words of an act.
func fillIn(s, kind string, rows int) string {
	end := rows + 1
	list := "Products"
	if kind == "rich" {
		list = "Goods"
	}
	s = strings.NewReplacer("{list}", list, "{all}", fmt.Sprintf("Products!A1:L%d", end)).Replace(s)
	return holes.ReplaceAllStringFunc(s, func(h string) string {
		var more int
		at, plus, _ := strings.Cut(strings.Trim(h, "{}"), "+")
		if plus != "" {
			fmt.Sscan(plus, &more)
		}
		if at == "mid" {
			return fmt.Sprint(rows/2 + more)
		}
		return fmt.Sprint(end + more)
	})
}

// commands are an act's, for a book of a kind and size.
func (a act) commands(kind string, rows int) ([]sheets.Command, error) {
	cmds, err := sheets.Parse(fillIn(a.do, kind, rows))
	if err == nil && a.input != "" {
		cmds[0].Input = fillIn(a.input, kind, rows)
	}
	return cmds, err
}
