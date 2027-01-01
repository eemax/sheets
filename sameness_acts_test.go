package sheets_test

import (
	"fmt"
	"math/rand"
	"strconv"
	"strings"

	"github.com/eemax/sheets"
)

// A samenessHand makes the acts of TestSameness: what somebody at a sheet could do
// next, by what is there. Many are refused, as they should be: how is compared too.
type samenessHand struct {
	*rand.Rand
	w     *sheets.Workbook
	names []string
	sheet string
	u     sheets.Area
	view  *sheets.View
}

func handOn(r *rand.Rand, w *sheets.Workbook) *samenessHand {
	h := &samenessHand{Rand: r, w: w, names: w.Sheets()}
	h.turn()
	return h
}

// turn goes to one of the sheets.
func (h *samenessHand) turn() {
	h.sheet = h.names[h.Intn(len(h.names))]
	h.u = h.w.Used(h.sheet)
	if h.view, _ = h.w.View(h.sheet); h.view == nil {
		h.view = &sheets.View{} // a chart sheet
	}
}

func oneOf[T any](h *samenessHand, some ...T) T { return some[h.Intn(len(some))] }

func (h *samenessHand) chance(percent int) bool { return h.Intn(100) < percent }

func (h *samenessHand) row() int { return h.line(h.u.Row2) }
func (h *samenessHand) col() int { return h.line(h.u.Col2) }

// line is a row or a column: one in use, the first, the last, right after it, or far off.
func (h *samenessHand) line(last int) int {
	switch h.Intn(12) {
	case 0:
		return 1
	case 1:
		return max(1, last)
	case 2:
		return last + 1
	case 3:
		return last + 2 + h.Intn(12)
	}
	return 1 + h.Intn(max(1, last))
}

func (h *samenessHand) table() (sheets.Table, bool) {
	if len(h.view.Tables) == 0 {
		return sheets.Table{}, false
	}
	return h.view.Tables[h.Intn(len(h.view.Tables))], true
}

// cell is a cell, now and then one at the edge of a table, of a merged block or of a filter.
func (h *samenessHand) cell() sheets.Place {
	p := sheets.Place{Sheet: h.sheet, Row: h.row(), Col: h.col()}
	var near []sheets.Area
	for _, t := range h.view.Tables {
		near = append(near, t.Area)
	}
	near = append(near, h.view.Merged...)
	if h.view.Filter.Row2 > 0 {
		near = append(near, h.view.Filter)
	}
	if len(near) > 0 && h.chance(25) {
		a := near[h.Intn(len(near))]
		p.Row, p.Col = oneOf(h, a.Row1, a.Row1+1, a.Row2, a.Row2+1), oneOf(h, a.Col1, a.Col2, a.Col2+1, (a.Col1+a.Col2)/2)
	}
	return p
}

// read is a cell some formula of the sheet reads: what is typed there goes on.
func (h *samenessHand) read() sheets.Place {
	var formulas []sheets.Place
	for p, c := range h.w.Cells(h.u) {
		if c.Formula != "" {
			formulas = append(formulas, p)
		}
	}
	if len(formulas) > 0 {
		if areas, _ := h.w.Reads(formulas[h.Intn(len(formulas))]); len(areas) > 0 {
			a := areas[h.Intn(len(areas))]
			return sheets.Place{Sheet: a.Sheet, Row: a.Row1 + h.Intn(min(a.Row2-a.Row1+1, 400)), Col: a.Col1 + h.Intn(min(a.Col2-a.Col1+1, 20))}
		}
	}
	return h.cell()
}

func (h *samenessHand) block() sheets.Area {
	p := h.cell()
	a := sheets.Area{Sheet: p.Sheet, Row1: p.Row, Col1: p.Col, Row2: p.Row + oneOf(h, 0, 0, 1, 2, 4, 9), Col2: p.Col + oneOf(h, 0, 0, 1, 2, 4)}
	return a
}

func (h *samenessHand) columns() sheets.Area {
	c := h.col()
	return sheets.Area{Sheet: h.sheet, Row1: 1, Row2: sheets.MaxRows, Col1: c, Col2: c + oneOf(h, 0, 0, 1, 2)}
}

func (h *samenessHand) rows() sheets.Area {
	r := h.row()
	return sheets.Area{Sheet: h.sheet, Col1: 1, Col2: sheets.MaxCols, Row1: r, Row2: r + oneOf(h, 0, 0, 1, 3)}
}

// target is any cells one can name.
func (h *samenessHand) target() string {
	switch h.Intn(14) {
	case 0, 1:
		return h.columns().String()
	case 2, 3:
		return h.rows().String()
	case 4:
		if t, ok := h.table(); ok {
			return t.Name + "[" + oneOf(h, append([]string{"#Headers", "#Data", "#Totals", "#All"}, t.Columns...)...) + "]"
		}
	case 5:
		if h.chance(30) {
			return h.sheet
		}
	case 6, 7, 8:
		return h.cell().String()
	}
	return h.block().String()
}

// bare is a reference without its sheet, now and then fixed.
func (h *samenessHand) bare(a sheets.Area) string {
	s := a.String()
	s = s[strings.LastIndex(s, "!")+1:]
	if h.chance(20) && a.Row1 == a.Row2 && a.Col1 == a.Col2 {
		i := strings.IndexAny(s, "0123456789")
		return oneOf(h, "$"+s, s[:i]+"$"+s[i:], "$"+s[:i]+"$"+s[i:])
	}
	return s
}

func (h *samenessHand) ref() string {
	p := h.cell()
	one := sheets.Area{Sheet: p.Sheet, Row1: p.Row, Col1: p.Col, Row2: p.Row, Col2: p.Col}
	if h.chance(20) {
		one.Sheet = h.names[h.Intn(len(h.names))]
		return one.String()
	}
	return h.bare(one)
}

func (h *samenessHand) formula() string {
	if t, ok := h.table(); ok && h.chance(30) {
		c := t.Columns[h.Intn(len(t.Columns))]
		return oneOf(h, "=SUM("+t.Name+"["+c+"])", "=[@["+c+"]]", "=COUNTA("+t.Name+"[#All])", "=SUBTOTAL(109,"+t.Name+"["+c+"])")
	}
	switch h.Intn(13) {
	case 0:
		return "=SUM(" + h.bare(h.block()) + ")"
	case 1:
		return "=SUM(" + h.bare(h.columns()) + ")"
	case 2:
		return "=IF(" + h.ref() + ">3,\"yes\"," + h.ref() + ")"
	case 3:
		return "=" + h.ref() + "&\" & \"&" + h.ref()
	case 4:
		return "=" + h.ref() + "/0"
	case 5:
		return "=IFERROR(VLOOKUP(" + h.ref() + "," + h.bare(h.block()) + ",1,FALSE),0)"
	case 6:
		return "=SUBTOTAL(" + oneOf(h, "9", "109", "103") + "," + h.bare(h.block()) + ")"
	case 7:
		return "=COUNTIF(" + h.columns().String() + ",\">3\")"
	case 8:
		return oneOf(h, "=SEQUENCE(2,2)", "=SUM(Units_0)", "=NoSuchName+1", "=FILTER(A1:A3,A1:A3=\"zz\")", "=UNIQUE("+h.bare(h.block())+")", "=1+", "=INDEX("+h.bare(h.block())+",1,1)")
	}
	return "=" + h.ref() + oneOf(h, "+", "*", "-") + h.ref()
}

func (h *samenessHand) value() string {
	switch h.Intn(14) {
	case 0, 1, 2, 3:
		return h.formula()
	case 4:
		return ""
	case 5:
		return oneOf(h, "a word", "Åäö & <b>", " spaces ", "two\nlines", "'007", "North", "x\ty")
	case 6:
		return oneOf(h, "12%", "$5.50", "1,200", "1e5", "-0", "17:30", "0.1")
	case 7:
		return fmt.Sprintf("2027-03-%02d", 1+h.Intn(28))
	case 8:
		return oneOf(h, "TRUE", "FALSE", "#N/A", "#DIV/0!")
	}
	return strconv.Itoa(h.Intn(4000)) + oneOf(h, "", "", ".5", ".125")
}

func (h *samenessHand) looks() []string {
	var out []string
	for range oneOf(h, 1, 1, 1, 2, 3) {
		out = append(out, oneOf(h, "bold", "nobold", "italic", "underline", "strike", "wrap", "fill=yellow", "fill=#12AB34", "fill=none", "color=red", "size=16", "font=Arial",
			"format=0.00", "format=currency", "format=percent", "format=date", "format=text", "format=general", "align=center", "align=right", "valign=top", "indent=2", "rotate=45",
			"border=all", "border=outline:medium:red", "border=bottom:double", "border=inner", "border=none", "width=18", "width=auto", "height=30", "reset", "merge", "unmerge"))
	}
	return out
}

func (h *samenessHand) letter() string {
	return sheets.Place{Sheet: "S", Col: 1 + h.Intn(max(1, h.u.Col2))}.String()[2:][:1]
}

// records is what a sort or a filter is about.
func (h *samenessHand) records() string {
	switch h.Intn(4) {
	case 0:
		return sheets.Place{Sheet: h.sheet}.String()
	case 1:
		if t, ok := h.table(); ok {
			return t.Name
		}
	case 2:
		if h.view.Filter.Row2 > 0 {
			return h.view.Filter.String()
		}
	}
	top := 1 + h.Intn(3)
	return sheets.Area{Sheet: h.sheet, Row1: top, Col1: 1, Row2: max(top+1, h.u.Row2-h.Intn(3)), Col2: max(1, h.u.Col2-h.Intn(2))}.String()
}

func words(before []string, more ...string) sheets.Command {
	return sheets.Cmd(append(before, more...)...)
}

// act is one command.
func (h *samenessHand) act() sheets.Command {
	if h.chance(35) {
		h.turn()
	}
	s := sheets.Place{Sheet: h.sheet}.String()
	several := func(a sheets.Area) []string {
		out := []string{a.String()}
		if h.chance(25) {
			out = append(out, "-n", strconv.Itoa(1+h.Intn(4)))
		}
		return out
	}
	switch n := h.Intn(100); {
	case n < 18: // set
		c := sheets.Cmd("set")
		for range oneOf(h, 1, 1, 1, 1, 2, 4) {
			at := h.cell().String()
			if h.chance(40) {
				at = h.read().String()
			} else if h.chance(20) {
				at = h.block().String()
			} else if t, ok := h.table(); ok && h.chance(15) {
				at = t.Name + "[" + oneOf(h, t.Columns...) + "]"
			}
			c.Words = append(c.Words, at, h.value())
		}
		if h.chance(4) {
			c.Words = append(c.Words, "--raw")
		}
		return c
	case n < 23:
		return words([]string{"rows", "insert"}, several(h.rows())...)
	case n < 28:
		return sheets.Cmd("rows", "delete", h.rows().String())
	case n < 32:
		if t, ok := h.table(); ok && h.chance(30) {
			return sheets.Cmd("cols", "insert", t.Name+"[New"+strconv.Itoa(h.Intn(9))+"]", oneOf(h, "=1+1", "="+t.Name+"[[#This Row],["+oneOf(h, t.Columns...)+"]]"))
		}
		return words([]string{"cols", "insert"}, several(h.columns())...)
	case n < 36:
		if t, ok := h.table(); ok && h.chance(30) {
			return sheets.Cmd("cols", "delete", t.Name+"["+oneOf(h, t.Columns...)+"]")
		}
		return sheets.Cmd("cols", "delete", h.columns().String())
	case n < 43: // clear
		c := sheets.Cmd("clear", h.target())
		if f := oneOf(h, "", "", "", "--all", "--format", "--notes", "--links"); f != "" {
			c.Words = append(c.Words, f)
		}
		return c
	case n < 52: // copy
		from := oneOf(h, h.block(), h.block(), h.columns(), h.rows())
		c := sheets.Cmd("copy", from.String(), h.landing(from))
		if f := oneOf(h, "", "", "", "--values", "--format", "--look", "--borders", "--rules"); f != "" {
			c.Words = append(c.Words, f)
		}
		return c
	case n < 59: // move
		from := oneOf(h, h.block(), h.block(), h.columns(), h.rows())
		return sheets.Cmd("move", from.String(), h.landing(from))
	case n < 73:
		return words([]string{"style", h.target()}, h.looks()...)
	case n < 80: // view
		c := sheets.Cmd("view", s)
		for range oneOf(h, 1, 1, 2) {
			bare := func(a sheets.Area) string { x := a.String(); return x[strings.LastIndex(x, "!")+1:] }
			c.Words = append(c.Words, oneOf(h, []string{"--freeze", oneOf(h, "none", "1", "2", bare(h.block())[:2])}, []string{"--gridlines", oneOf(h, "on", "off")}, []string{"--zoom", strconv.Itoa(60 + h.Intn(100))},
				[]string{"--hide", bare(h.columns())}, []string{"--hide", bare(h.rows())}, []string{"--show", bare(h.columns())}, []string{"--show", bare(h.rows())}, []string{"--active"}, []string{"--tab", oneOf(h, "red", "none")})...)
		}
		return c
	case n < 83:
		return sheets.Cmd("note", h.cell().String(), oneOf(h, "look here", "two\nlines & <more>", ""))
	case n < 86: // link
		c := sheets.Cmd("link", h.cell().String(), oneOf(h, "https://example.com/x?a=1&b=2", h.names[0]+"!A1", "", "mailto:a@example.com"))
		if h.chance(30) {
			c.Words = append(c.Words, oneOf(h, "--text", "--tip"), "Go there")
		}
		return c
	case n < 89: // sort
		c := words([]string{"sort", h.records()}, []string{h.letter() + oneOf(h, "", ":desc"), h.letter()}[:1+h.Intn(2)]...)
		if h.Intn(4) == 0 {
			c.Words = append(c.Words, "--language", oneOf(h, "sv", "da", "nb", "en"))
		}
		return c
	case n < 93: // filter
		c := sheets.Cmd("filter", h.records())
		if h.chance(35) {
			c.Words = append(c.Words, oneOf(h, "--clear", "--reapply", "--off"))
		} else {
			c.Words = append(c.Words, h.letter()+oneOf(h, " > 2", " not blank", " <> x", " top 3", " contains a", " blank", " = North"))
		}
		return c
	case n < 95: // read: said of a workbook whose file may not be written
		return oneOf(h, sheets.Cmd("info"), sheets.Cmd("name", "--list"), sheets.Cmd("note", "--list"), sheets.Cmd("link", "--list"), sheets.Cmd("view", s), sheets.Cmd("filter", s), sheets.Cmd("read", s), sheets.Cmd("peek", s),
			sheets.Cmd("style", h.block().String(), "--show"), sheets.Cmd("style", "--list"), sheets.Cmd("cond", s, "--list"), sheets.Cmd("chart", "list"), sheets.Cmd("find", "a"), sheets.Cmd("lint"), sheets.Cmd("check"))
	}
	switch h.Intn(9) { // what stands between those a hand does most
	case 0:
		return sheets.Cmd(oneOf(h, "rows", "cols"), oneOf(h, "group", "ungroup", "fold", "unfold"), oneOf(h, h.rows(), h.columns()).String())
	case 1:
		return sheets.Cmd("name", h.block().String(), oneOf(h, "Units_0", "Mine", "Other"))
	case 2:
		return sheets.Cmd("cond", h.block().String(), oneOf(h, "> 3", "bars", "duplicates"), "fill=red")
	case 3:
		return sheets.Cmd("validate", h.block().String(), "list", "a,b,North")
	case 4:
		return oneOf(h, sheets.Cmd("sheet", "add", "New "+strconv.Itoa(h.Intn(9))), sheets.Cmd("sheet", "rename", h.sheet, h.sheet+"2"), sheets.Cmd("sheet", "copy", h.sheet, "Copy "+strconv.Itoa(h.Intn(9))),
			sheets.Cmd("sheet", oneOf(h, "hide", "show"), h.sheet), sheets.Cmd("sheet", "delete", h.sheet, "--force"), sheets.Cmd("sheet", "move", h.sheet, "--first"))
	case 5:
		return sheets.Command{Words: []string{"write", h.cell().String()}, Input: "a\t1\nb\t=1+1\n"}
	case 6:
		return sheets.Cmd("fill", h.block().String(), oneOf(h, "1", "Jan", "2026-01-31"))
	case 7:
		return sheets.Cmd("replace", oneOf(h, "a", "North", "1"), oneOf(h, "b", "South", ""), s)
	}
	if t, ok := h.table(); ok {
		return oneOf(h, sheets.Cmd("table", "remove", t.Name), sheets.Cmd("table", "style", t.Name, "TableStyleMedium4"), sheets.Cmd("table", "total", t.Name), sheets.Cmd("table", "total", t.Name, "--off"))
	}
	return sheets.Cmd("table", "add", h.block().String(), "--name", "Made_1")
}

// landing is where cells go: a cell, or for whole rows and columns some of the same.
func (h *samenessHand) landing(from sheets.Area) string {
	if h.chance(25) {
		h.turn()
	}
	switch {
	case from.Row2 == sheets.MaxRows && h.chance(70):
		to := h.columns()
		to.Col2 = to.Col1 + from.Col2 - from.Col1
		return to.String()
	case from.Col2 == sheets.MaxCols && h.chance(70):
		to := h.rows()
		to.Row2 = to.Row1 + from.Row2 - from.Row1
		return to.String()
	case h.chance(10):
		return h.block().String()
	}
	return h.cell().String()
}

// acts are the commands of one Run.
func (h *samenessHand) acts() []sheets.Command {
	n := 1
	if h.chance(15) {
		n = 2 + h.Intn(3)
	}
	var out []sheets.Command
	for range n {
		c := h.act()
		c.JSON = h.chance(4)
		out = append(out, c)
	}
	return out
}
