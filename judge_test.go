package sheets_test

import (
	"cmp"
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
)

// A judge of Change.Again that shares nothing with it. It knows the words of
// the commands and what Excel does with them, reads the workbooks through the
// package as any program would, and works out by itself what each cell has to
// hold: by which row a cell belongs to and which column, not by any Way.
//
// The rules, in short: every cell has what the same command would have given it
// had the earlier change not been made (or been made before), or the change is
// refused with a reason.
//
//   - a relative reference to the cell's own row stays in its row; the column is
//     the same one, wherever it is now;
//   - a fixed line is a place of the sheet: it goes with lines put in or taken
//     out and with cells moved. In a sort nothing tells whether the place is meant or
//     the row that stood there: read by its place, it is refused where another
//     stands there now;
//   - a relative one to a row d away stays d away through a sort, and follows
//     what it read through lines in or out; a neighbour of the same fill that is
//     gone gives way to the next one; else what is gone is a reason to refuse;
//   - one cell alone that a sort moved, reading another sorted row: refused;
//   - a range goes as Excel has it; where a line came right beside it, it may
//     have been meant too: refused. So is a formula filled down that reads some
//     lines away, where one came in between: but a running total goes on;
//   - a formula filled over some of the rows sorted, and not the others, reading
//     other rows; one that spills, in a row sorted: refused;
//   - cells beside those sorted, in rows that held nothing else, are of the rows
//     where they are joined to them, as Excel tells a table, or read their own row.
//     With an empty cell between it cannot be told whether they go with the rows or
//     stand by themselves: refused, where that makes a difference;
//   - a row written, of a block, where nothing stood, that is gone: refused;
//   - conditional formats and dropdowns: the same, cell by cell; they may cover
//     rows put in between their cells;
//   - a constant, a look, a note, a cleared cell: on the same cells.
//
// Where the rules do not say, or two of them meet, the judge says so and lets
// anything pass: TestJudgeRandom -v lists those, with an example of each.

// ---- References

// A jref is a reference as a formula has it. A single cell has both ends alike.
type jref struct {
	sheet          string
	r1, c1, r2, c2 int
	fr1, fc1       bool // fixed with $
	fr2, fc2       bool
	span           bool
	cols           bool // whole columns: the rows say nothing
	d1, d2         int  // how many rows away the ends were when the formula was made
	e1, e2         int  // and how many columns
}

var jrefs = regexp.MustCompile(`(?:('(?:[^']|'')+'|[\p{L}_][\p{L}0-9_.]*)!)?(?:(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?::(\$?)([A-Z]{1,3})(\$?)([0-9]+))?|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3}))`)

// jword is the end of a word, in which what looks like a cell is none.
var jword = regexp.MustCompile(`[\p{L}0-9_#.]$`)

func jcol(s string) (n int) {
	for _, c := range s {
		n = n*26 + int(c-'A') + 1
	}
	return n
}

func jletters(n int) (s string) {
	for ; n > 0; n = (n - 1) / 26 {
		s = string(rune('A'+(n-1)%26)) + s
	}
	return s
}

// jread takes a formula apart: the text with @ for every reference, and those,
// for the cell it is in.
func jread(text string, at sheets.Place) (string, []jref) {
	var frame strings.Builder
	var refs []jref
	last := 0
	for _, m := range jrefs.FindAllStringSubmatchIndex(text, -1) {
		if m[0] > 0 && jword.MatchString(text[:m[0]]) {
			continue
		}
		part := func(i int) string {
			if m[2*i] < 0 {
				return ""
			}
			return text[m[2*i]:m[2*i+1]]
		}
		q := jref{sheet: at.Sheet}
		if s := part(1); s != "" {
			q.sheet = strings.ReplaceAll(strings.Trim(s, "'"), "''", "'")
		}
		if part(11) != "" {
			q.cols, q.span, q.r1, q.r2 = true, true, 1, sheets.MaxRows
			q.fr1, q.fr2 = true, true
			q.fc1, q.c1, q.fc2, q.c2 = part(10) != "", jcol(part(11)), part(12) != "", jcol(part(13))
		} else {
			q.fc1, q.c1, q.fr1 = part(2) != "", jcol(part(3)), part(4) != ""
			q.r1, _ = strconv.Atoi(part(5))
			q.r2, q.c2, q.fr2, q.fc2 = q.r1, q.c1, q.fr1, q.fc1
			if part(7) != "" {
				q.span = true
				q.fc2, q.c2, q.fr2 = part(6) != "", jcol(part(7)), part(8) != ""
				q.r2, _ = strconv.Atoi(part(9))
			}
		}
		q.d1, q.d2, q.e1, q.e2 = q.r1-at.Row, q.r2-at.Row, q.c1-at.Col, q.c2-at.Col
		frame.WriteString(text[last:m[0]] + "@")
		last = m[1]
		refs = append(refs, q.inOrder())
	}
	return frame.String() + text[last:], refs
}

// inOrder has the upper left end first, as Excel writes a range.
func (q jref) inOrder() jref {
	if q.r1 > q.r2 {
		q.r1, q.r2, q.fr1, q.fr2, q.d1, q.d2 = q.r2, q.r1, q.fr2, q.fr1, q.d2, q.d1
	}
	if q.c1 > q.c2 {
		q.c1, q.c2, q.fc1, q.fc2, q.e1, q.e2 = q.c2, q.c1, q.fc2, q.fc1, q.e2, q.e1
	}
	return q
}

func (q jref) same(o jref) bool {
	q, o = q.inOrder(), o.inOrder()
	if q.r1 == q.r2 && q.span { // C$3:C3 is C3:C$3
		q.fr1, q.fr2 = q.fr1 && q.fr2, q.fr1 || q.fr2
		o.fr1, o.fr2 = o.fr1 && o.fr2, o.fr1 || o.fr2
	}
	return q.sheet == o.sheet && q.cols == o.cols && q.r1 == o.r1 && q.r2 == o.r2 && q.c1 == o.c1 && q.c2 == o.c2 &&
		q.fr1 == o.fr1 && q.fr2 == o.fr2 && q.fc1 == o.fc1 && q.fc2 == o.fc2
}

// text writes the reference for a cell on a sheet.
func (q jref) text(on string) string {
	end := func(fc bool, c int, fr bool, r int) string {
		s := jletters(c)
		if fc {
			s = "$" + s
		}
		if q.cols {
			return s
		}
		if fr {
			s += "$"
		}
		return s + strconv.Itoa(r)
	}
	s := end(q.fc1, q.c1, q.fr1, q.r1)
	if q.span {
		s += ":" + end(q.fc2, q.c2, q.fr2, q.r2)
	}
	if q.sheet == on {
		return s
	}
	return strings.TrimSuffix(sheets.Place{Sheet: q.sheet, Row: 1, Col: 1}.String(), "A1") + s
}

func jwrite(frame string, refs []jref, on string) string {
	for _, q := range refs {
		frame = strings.Replace(frame, "@", q.text(on), 1)
	}
	return frame
}

// jfill is a formula as Excel fills it from one cell into another.
func jfill(text string, from, to sheets.Place) string {
	frame, refs := jread(text, from)
	for i := range refs {
		q := &refs[i]
		shift := func(x *int, fixed bool, by int) {
			if !fixed {
				*x += by
			}
		}
		shift(&q.r1, q.fr1, to.Row-from.Row)
		shift(&q.r2, q.fr2, to.Row-from.Row)
		shift(&q.c1, q.fc1, to.Col-from.Col)
		shift(&q.c2, q.fc2, to.Col-from.Col)
		refs[i] = q.inOrder()
	}
	return jwrite(frame, refs, from.Sheet)
}

var jrow = regexp.MustCompile(`\{r([+-][0-9]+)?\}`)

// jrows puts the row in for {r}.
func jrows(text string, row int) string {
	return jrow.ReplaceAllStringFunc(text, func(m string) string {
		by, _ := strconv.Atoi(m[2 : len(m)-1])
		return strconv.Itoa(row + by)
	})
}

// ---- What moves cells

// A jstep is one command of the earlier change, read from its words.
type jstep struct {
	op             string // rows in, rows out, cols in, cols out, move, sort, rename; "" for one that moves nothing
	sheet, to      string
	at, n          int
	r1, c1, r2, c2 int
	edge           int // of a sort: its last column, where c2 takes in the empty ones beside it
	dr, dc         int
	undone         bool        // the way back of a move
	perm           map[int]int // of a sort: where each row went
	words          []string
}

func jstepOf(words []string) (s jstep, err error) {
	s.words = words
	if len(words) < 3 {
		return s, nil
	}
	a, ok := sheets.Over(words[len(words)-1])
	switch words[0] + " " + words[1] {
	case "rows insert", "rows delete":
		s.sheet, s.at, s.n = a.Sheet, a.Row1, a.Row2-a.Row1+1
		s.op = map[string]string{"insert": "rows in", "delete": "rows out"}[words[1]]
	case "cols insert", "cols delete":
		s.sheet, s.at, s.n = a.Sheet, a.Col1, a.Col2-a.Col1+1
		s.op = map[string]string{"insert": "cols in", "delete": "cols out"}[words[1]]
	case "sheet rename":
		s.op, s.sheet, s.to, ok = "rename", words[2], words[3], true
	default:
		switch words[0] {
		case "sort", "move":
			from, ok1 := sheets.Over(words[1])
			s.op, s.sheet = words[0], from.Sheet
			s.r1, s.c1, s.r2, s.c2 = from.Row1, from.Col1, from.Row2, from.Col2
			if words[0] == "move" {
				s.dr, s.dc = a.Row1-from.Row1, a.Col1-from.Col1
				ok = ok && a.Sheet == from.Sheet
			} else {
				ok = true
			}
			ok = ok && ok1
		default:
			ok = true
		}
	}
	if !ok {
		return s, fmt.Errorf("the judge does not read %q", words)
	}
	return s, nil
}

// sorted fills in where a sort put the rows, by the names in column A; rows
// without one are alike, and keep their order.
func (s *jstep) sorted(before, after *sheets.Workbook) {
	was := map[string][]int{}
	for r := s.r1; r <= s.r2; r++ {
		name := before.Cell(sheets.Place{Sheet: s.sheet, Row: r, Col: 1}).String()
		was[name] = append(was[name], r)
	}
	s.edge, s.c2 = s.c2, sheets.MaxCols // with what is empty to the right of them
	for r := s.r1; r <= s.r2; r++ {
		for c := s.edge + 1; c <= min(s.c2, before.Used(s.sheet).Col2); c++ {
			if before.Cell(sheets.Place{Sheet: s.sheet, Row: r, Col: c}).String() != "" {
				s.c2 = c - 1
			}
		}
	}
	s.perm = map[int]int{}
	for r := s.r1; r <= s.r2; r++ {
		name := after.Cell(sheets.Place{Sheet: s.sheet, Row: r, Col: 1}).String()
		if len(was[name]) == 0 {
			panic("the judge lost a row in a sort: " + name)
		}
		s.perm[was[name][0]] = r
		was[name] = was[name][1:]
	}
}

func (s jstep) back() jstep {
	b := s
	switch s.op {
	case "rows in", "cols in":
		b.op = s.op[:5] + "out"
	case "rows out", "cols out":
		b.op = s.op[:5] + "in"
	case "move":
		b.r1, b.r2, b.c1, b.c2, b.dr, b.dc = s.r1+s.dr, s.r2+s.dr, s.c1+s.dc, s.c2+s.dc, -s.dr, -s.dc
		b.undone = !s.undone
	case "sort":
		b.perm = map[int]int{}
		for from, to := range s.perm {
			b.perm[to] = from
		}
	case "rename":
		b.sheet, b.to = s.to, s.sheet
	}
	return b
}

func (s jstep) has(sheet string, r, c int) bool {
	return sheet == s.sheet && s.r1 <= r && r <= s.r2 && s.c1 <= c && c <= s.c2
}

// pastes tells whether a move pastes over a cell that it does not take along.
func (s jstep) pastes(sheet string, r, c int) bool {
	return s.has(sheet, r-s.dr, c-s.dc) && !s.has(sheet, r, c)
}

// cell is where a cell goes; false when it is gone.
func (s jstep) cell(p sheets.Place) (sheets.Place, bool) {
	if p.Sheet != s.sheet {
		return p, true
	}
	line := &p.Row
	if strings.HasPrefix(s.op, "cols") {
		line = &p.Col
	}
	switch s.op {
	case "rows in", "cols in":
		if *line >= s.at {
			*line += s.n
		}
	case "rows out", "cols out":
		if *line >= s.at+s.n {
			*line -= s.n
		} else if *line >= s.at {
			return p, false
		}
	case "move":
		if s.has(p.Sheet, p.Row, p.Col) {
			p.Row, p.Col = p.Row+s.dr, p.Col+s.dc
		} else if s.pastes(p.Sheet, p.Row, p.Col) {
			return p, false
		}
	case "sort":
		if s.has(p.Sheet, p.Row, p.Col) {
			p.Row = s.perm[p.Row]
		}
	case "rename":
		p.Sheet = s.to
	}
	return p, true
}

// ---- What the later change says

// A jcell is one cell a command is about, and what it gives it.
type jcell struct {
	was, at sheets.Place
	gone    string // the step that took it
	text    string // the formula, the test, the rule; or the value
	frame   string
	refs    [][]jref     // of each reference, the readings the rules allow
	open    map[int]bool // the references the rules leave open: led no further
	or      string       // another reading: what the same copy gives there
	must    string       // why it has to be refused
	unclear string       // where the rules do not say
	stop    string       // why it has to be refused, whatever else is said of it
}

// stops tells why a formula has to be refused though what it reads is all there:
// at is where the cell stands after the step, q and now a reference before and
// after it.
func (s jstep) stops(j *jjob, t *jcell, q, now jref, at sheets.Place, rows, cols map[int]bool) string {
	came := func(sheet string, row, col int) bool { // a line put in
		return sheet == s.sheet && (s.op == "rows in" && s.at <= row && row < s.at+s.n || s.op == "cols in" && s.at <= col && col < s.at+s.n)
	}
	q, now = q.inOrder(), now.inOrder()
	home := q.sheet == t.at.Sheet
	if q.span && !q.cols {
		top, bottom := !home || q.fr1 || q.r1 != t.at.Row, !home || q.fr2 || q.r2 != t.at.Row
		left, right := !home || q.fc1 || q.c1 != t.at.Col, !home || q.fc2 || q.c2 != t.at.Col
		if q.r1 != q.r2 && (top && came(q.sheet, now.r1-1, 0) || bottom && came(q.sheet, now.r2+1, 0)) ||
			q.c1 != q.c2 && (left && came(q.sheet, 0, now.c1-1) || right && came(q.sheet, 0, now.c2+1)) {
			return "a line came right beside a range it reads"
		}
	}
	if j.fill && home && !q.cols {
		// How many rows and columns it was given to.
		deep, wide := map[int]bool{}, map[int]bool{}
		for _, x := range j.cells {
			deep[x.was.Row], wide[x.was.Col] = true, true
		}
		for _, e := range []struct {
			fixed             bool
			away, was, now, r int
		}{{q.fc1, q.c1 - t.at.Col, q.c1, now.c1, q.r1}, {q.fc2, q.c2 - t.at.Col, q.c2, now.c2, q.r2}} {
			if s.op != "cols in" || e.fixed || e.away == 0 || max(q.c1, q.c2)-t.at.Col <= -len(wide) || min(q.c1, q.c2)-t.at.Col >= len(wide) || max(e.away, -e.away) == 1 && cols[e.was] && rows[e.r] {
				continue
			}
			for c := min(e.now, at.Col) + 1; c < max(e.now, at.Col); c++ {
				if came(q.sheet, 0, c) {
					return "a line came between a cell and what it reads"
				}
			}
		}
		for _, e := range []struct {
			fixed        bool
			away         int
			was, from, c int
		}{{q.fr1, q.d1, q.r1, now.r1, q.c1}, {q.fr2, q.d2, q.r2, now.r2, q.c2}} {
			if e.fixed || e.away == 0 || len(deep) < 2 {
				continue
			}
			next := (e.away == 1 || e.away == -1) && cols[e.c] && rows[e.was] // of the same fill
			for r := min(e.from, at.Row) + 1; r < max(e.from, at.Row); r++ {
				if !next && max(q.r1, q.r2)-t.at.Row > -len(deep) && min(q.r1, q.r2)-t.at.Row < len(deep) && s.op == "rows in" && came(q.sheet, r, 0) {
					return "a line came between a cell and what it reads"
				}
			}
			if s.op == "sort" && s.has(t.at.Sheet, t.at.Row, t.at.Col) {
				first, last := s.among(t.at.Row)
				for r := first; r <= last; r++ {
					if !rows[r] {
						return "it is given to some of the rows sorted, and reads others"
					}
				}
			}
		}
	}
	if s.op == "sort" && q.span && q.r1 != q.r2 && !strings.Contains(t.frame, "(") && j.what == "formula" && s.has(t.at.Sheet, t.at.Row, t.at.Col) {
		if first, last := s.among(t.at.Row); first < last {
			return "it spills, in a row that was sorted"
		}
	}
	return ""
}

// moves tells whether a sort put any row elsewhere.
func (s jstep) moves() bool {
	for from, to := range s.perm {
		if from != to {
			return true
		}
	}
	return false
}

// among gives the least rows around one that a sort puts in another order among
// themselves: that one alone where it stays, with those before it before it.
func (s jstep) among(row int) (first, last int) {
	first = s.r1
	for r, most := s.r1, 0; r <= s.r2; r++ {
		most = max(most, s.perm[r])
		if most == r {
			if first <= row && row <= r {
				return first, r
			}
			first = r + 1
		}
	}
	return first, s.r2
}

// A jjob is what one command does: the same kind of thing to all its cells.
type jjob struct {
	what  string // formula, value, empty, cond, dropdown, source, look, note
	cells []*jcell
	fill  bool // the same for a range of cells: one formula, or {r}
	typed bool // a block written, each cell with its own words
	group bool // a rule about its cells together: top 3, bars
	copy  bool
	col   int    // the column a copy of several cells takes
	from  *jcell // what a copy takes, where it takes one cell
	own   bool   // it says {r}
	apart bool   // it stands by itself beside rows sorted, and stays
	vague string // why it is left open whether it goes with rows sorted
}

const jlook, jpaint, jnote = "#12AB34", "#AB3412", "look here"

func jeach(a sheets.Area) (cells []sheets.Place) {
	for r := a.Row1; r <= a.Row2; r++ {
		for c := a.Col1; c <= a.Col2; c++ {
			cells = append(cells, sheets.Place{Sheet: a.Sheet, Row: r, Col: c})
		}
	}
	return cells
}

func jjobsOf(c sheets.Command, before *sheets.Workbook) (jobs []*jjob, err error) {
	w := c.Words
	bad := fmt.Errorf("the judge does not read %q", w)
	if len(w) < 2 {
		return nil, bad
	}
	over := func(ref string) sheets.Area {
		a, ok := sheets.Over(ref)
		if !ok {
			err = bad
		}
		return a
	}
	all := func(j *jjob, a sheets.Area, text func(p sheets.Place) string) *jjob {
		for _, p := range jeach(a) {
			j.cells = append(j.cells, &jcell{was: p, at: p, text: text(p)})
		}
		jobs = append(jobs, j)
		return j
	}
	area := over(w[1])
	first := sheets.Place{Sheet: area.Sheet, Row: area.Row1, Col: area.Col1}
	filled := func(text string) func(sheets.Place) string {
		return func(p sheets.Place) string {
			if strings.Contains(text, "{r") {
				return jrows(text, p.Row)
			}
			return jfill(text, first, p)
		}
	}
	many := func(a sheets.Area) bool { return a.Row1 != a.Row2 || a.Col1 != a.Col2 }
	switch w[0] {
	case "set":
		for i := 1; i+1 < len(w); i += 2 {
			a, text := over(w[i]), w[i+1]
			first = sheets.Place{Sheet: a.Sheet, Row: a.Row1, Col: a.Col1}
			if strings.HasPrefix(text, "=") {
				all(&jjob{what: "formula", fill: many(a), own: strings.Contains(text, "{r")}, a, filled(text))
			} else {
				all(&jjob{what: "value", fill: many(a)}, a, func(sheets.Place) string { return text })
			}
		}
	case "write":
		rows := strings.Split(strings.TrimSuffix(c.Input, "\n"), "\n")
		for i := range strings.Split(rows[0], "\t") {
			f, v := &jjob{what: "formula", typed: true}, &jjob{what: "value", fill: len(rows) > 1}
			for k, row := range rows {
				p := sheets.Place{Sheet: first.Sheet, Row: first.Row + k, Col: first.Col + i}
				text := strings.Split(row, "\t")[i]
				j := v
				if strings.HasPrefix(text, "=") {
					j = f
					f.own = f.own || strings.Contains(text, "{r")
					f.fill = f.fill || strings.Contains(text, "{r") && len(rows) > 1
				}
				j.cells = append(j.cells, &jcell{was: p, at: p, text: jrows(text, p.Row)})
			}
			for _, j := range []*jjob{f, v} {
				if len(j.cells) > 0 {
					jobs = append(jobs, j)
				}
			}
		}
	case "copy":
		to := over(w[2])
		if to.Row2-to.Row1 < area.Row2-area.Row1 {
			to.Row2 = to.Row1 + area.Row2 - area.Row1
		}
		j := &jjob{what: "value", copy: true, fill: true}
		all(j, to, func(p sheets.Place) string {
			from := first
			if many(area) {
				from.Row += p.Row - to.Row1
			}
			if held := before.Cell(from); held.Formula != "" {
				j.what = "formula"
				return jfill(held.Formula, from, p)
			} else {
				return held.String()
			}
		})
		if !many(area) {
			j.from = &jcell{was: first, at: first}
		} else if area.Row1 != to.Row1 || area.Col1 != area.Col2 {
			err = bad
		} else {
			j.col = area.Col1
		}
	case "cond":
		// The listing leaves the = of an operand out.
		test := regexp.MustCompile(`^([<>=]+ )=`).ReplaceAllString(w[2], "$1")
		j := all(&jjob{what: "cond", fill: many(area)}, area, filled(test))
		j.group = !regexp.MustCompile(`^[=<>]`).MatchString(w[2])
	case "validate":
		if w[2] == "--source" {
			all(&jjob{what: "source", fill: many(area)}, area, filled("list "+w[3]))
			break
		}
		all(&jjob{what: "dropdown", fill: many(area)}, area, filled(strings.Join(w[2:], " ")))
	case "style":
		all(&jjob{what: "look", fill: many(area)}, area, func(sheets.Place) string { return "" })
	case "note":
		all(&jjob{what: "note"}, area, func(sheets.Place) string { return "" })
	case "clear":
		all(&jjob{what: "empty", fill: many(area)}, area, func(sheets.Place) string { return "" })
	default:
		return nil, bad
	}
	for _, j := range jobs {
		if j.what == "value" || j.group {
			continue
		}
		for _, t := range j.cells {
			var refs []jref
			t.frame, refs = jread(t.text, t.was)
			for _, q := range refs {
				t.refs = append(t.refs, []jref{q})
			}
		}
	}
	return jobs, err
}

// lead takes a command's cells, and what their formulas read, through the steps
// from the workbook it was made on to the one it is made again on.
func (j *jjob) lead(steps []jstep) {
	for _, s := range steps {
		if j.apart && s.op == "sort" {
			s.c2 = s.edge
		}
		// The lines the cells take up before this step: a line among them that
		// goes is one of the same fill.
		rows, cols := map[int]bool{}, map[int]bool{}
		for _, t := range j.cells {
			if t.gone == "" {
				rows[t.at.Row], cols[t.at.Col] = true, true
			}
		}
		for _, t := range j.cells {
			if t.gone != "" {
				continue
			}
			p, ok := s.cell(t.at)
			if !ok {
				t.gone = s.op
				continue
			}
			for i, readings := range t.refs {
				if t.open[i] {
					continue
				}
				var next []jref
				for _, q := range readings {
					out, must, unclear := s.ref(j, q, t.at, p, rows, cols)
					if why := s.stops(j, t, q, out[0], p, rows, cols); why != "" && !j.copy {
						t.stop = cmp.Or(t.stop, why)
					}
					if must != "" && len(readings) > 1 {
						must, unclear = "", "one of two readings is gone"
					}
					t.must, t.unclear = cmp.Or(t.must, must), cmp.Or(t.unclear, unclear)
					if unclear != "" {
						if t.open == nil {
							t.open = map[int]bool{}
						}
						t.open[i] = true
					}
					next = append(next, out...)
				}
				t.refs[i] = next
			}
			t.at = p
		}
		if j.from != nil && j.from.gone == "" {
			if p, ok := s.cell(j.from.at); ok {
				j.from.at = p
			} else {
				j.from.gone = s.op
			}
		}
	}
}

// jstand finds out which jobs of a command stand by themselves beside rows that
// were sorted. It says why they have to be refused.
func jstand(name string, jobs []*jjob, before *sheets.Workbook, steps []jstep) (must string) {
	mine := map[sheets.Place]bool{}
	for _, j := range jobs {
		for _, t := range j.cells {
			mine[t.was] = true
		}
	}
	alone := slices.Clone(steps) // for what stands by itself
	for i := range alone {
		alone[i].c2 = min(alone[i].c2, cmp.Or(alone[i].edge, sheets.MaxCols))
	}
	units := [][]*jjob{jobs}
	if name != "write" {
		units = nil
		for _, j := range jobs {
			units = append(units, []*jjob{j})
		}
	}
	for _, unit := range units {
		own := false   // reads its own row
		other := false // reads what makes it matter which row is whose
		cells := map[sheets.Place]bool{}
		for _, j := range unit {
			own = own || j.own
			for _, t := range j.cells {
				cells[t.was] = true
				for _, refs := range t.refs {
					q := refs[0]
					if q.cols {
						continue
					}
					if q.sheet != t.was.Sheet {
						other = other || !q.fr1 || !q.fr2
						continue
					}
					if mine := !q.fr1 && q.r1 == t.was.Row || !q.fr2 && q.r2 == t.was.Row; j.copy { // the cell it is a copy of has a row of its own
						other = other || mine
					} else {
						own = own || mine
					}
				}
			}
		}
		stays, goes := false, false
		for k, s := range steps {
			if s.op != "sort" || s.edge == s.c2 {
				continue
			}
			beside := func(p sheets.Place) (sheets.Place, bool) { // beside the rows sorted
				at, ok := jled(steps[:k], p)
				return at, ok && s.has(at.Sheet, at.Row, at.Col) && at.Col > s.edge
			}
			some, joined, gone := false, false, false
			went, stood := map[sheets.Place]sheets.Place{}, map[sheets.Place]sheets.Place{}
			for p := range cells {
				for i, z := range steps { // in a column that was sorted with them once
					for _, way := range [][]jstep{steps, alone} {
						at, ok := jled(way[:i], p)
						joined = joined || ok && z.op == "sort" && z.moves() && z.has(at.Sheet, at.Row, at.Col) && at.Col <= z.edge
					}
				}
				_, ok := beside(p)
				if !ok {
					continue
				}
				goes, ok1 := jled(steps, p)
				stands, ok2 := jled(alone, p)
				some, gone = true, gone || ok1 != ok2
				if ok1 {
					went[p] = goes
				}
				if ok2 {
					stood[p] = stands
				}
				for q := p; ; {
					if q.Col--; q.Col < 1 {
						joined = true
						break
					}
					if _, ok := beside(q); !ok {
						joined = true
						break
					}
					head := q // above the rows sorted
					for above := q; above.Row > 1; {
						above.Row--
						if _, ok := beside(above); ok {
							head = above
						}
					}
					for head.Row--; head.Row > 0; head.Row-- {
						_, ok := jled(steps[:k], head)
						for i, z := range steps { // one that another sort had among its rows is no header
							at, there := jled(steps[:i], head)
							ok = ok && !(there && z.op == "sort" && z.has(at.Sheet, at.Row, at.Col))
						}
						if ok { // not a row that is gone
							break
						}
					}
					if !mine[q] && jholds(before.Cell(q)) == "" && (head.Row < 1 || jholds(before.Cell(head)) == "") {
						break
					}
				}
			}
			switch {
			case !some:
				continue
			case joined || own:
				goes = true
				continue
			}
			moved := gone || !maps.Equal(went, stood)
			if moved && other {
				for _, j := range unit {
					j.vague = "with a gap beside the rows sorted, and reads something row by row"
				}
			}
			if len(unit) == 1 { // the same in all of its cells: which of them is which does not matter
				var a, b []sheets.Place
				for p := range cells {
					if q, ok := jled(steps, p); ok {
						a = append(a, q)
					}
					if q, ok := jled(alone, p); ok {
						b = append(b, q)
					}
				}
				moved = len(a) != len(b) || slices.ContainsFunc(a, func(p sheets.Place) bool { return !slices.Contains(b, p) })
			}
			if moved {
				must = "with a gap beside the rows sorted: whether it goes with them cannot be told"
			}
			stays = true
		}
		for _, j := range unit {
			j.apart = stays && !goes
		}
	}
	return must
}

// jled is where a cell stands after the steps.
func jled(steps []jstep, p sheets.Place) (sheets.Place, bool) {
	ok := true
	for _, s := range steps {
		if ok {
			p, ok = s.cell(p)
		}
	}
	return p, ok
}

func jbetween(x, a, b int) bool { return min(a, b) < x && x < max(a, b) }

// parts tells whether a reference has some of the rows that a sort put elsewhere,
// and not those that stand in their places after.
func (s jstep) parts(q jref) bool {
	q = q.inOrder()
	for from, to := range s.perm {
		if from == to || from < q.r1 || from > q.r2 || to >= q.r1 && to <= q.r2 {
			continue
		}
		for c := q.c1; c <= q.c2; c++ {
			if s.has(q.sheet, from, c) {
				return true
			}
		}
	}
	return false
}

// ref is what a reference in a cell reads after a step, which takes that cell
// from p to now: the readings the rules allow, or why it has to be refused, or
// what the rules leave open.
func (s jstep) ref(j *jjob, q jref, p, now sheets.Place, rows, cols map[int]bool) (out []jref, must, unclear string) {
	home := q.sheet == p.Sheet
	switch s.op {
	case "rename":
		if q.sheet == s.sheet {
			q.sheet = s.to
		}

	case "rows in", "rows out", "cols in", "cols out":
		down := strings.HasPrefix(s.op, "rows")
		if q.sheet != s.sheet {
			// Lines of the cell's own sheet, and a reference to another: rule 3
			// has it follow what it read, the command typed there would count
			// from the cell. Both are let pass.
			out = append(out, q)
			if p.Sheet == s.sheet && j.fill {
				lines, by, cell := rows, now.Row-p.Row, p.Row
				if !down {
					lines, by, cell = cols, now.Col-p.Col, p.Col
				}
				first := cell
				for l := range lines {
					first = min(first, l)
				}
				if s.at <= first { // what lies above all of the fill shifts it whole
					if strings.HasSuffix(s.op, "in") {
						by = 0
					} else {
						by += max(0, min(s.n, first-s.at))
					}
				}
				o := q
				if down && !q.cols {
					if !q.fr1 {
						o.r1 += by
					}
					if !q.fr2 {
						o.r2 += by
					}
				} else if !down {
					if !q.fc1 {
						o.c1 += by
					}
					if !q.fc2 {
						o.c2 += by
					}
				}
				if !o.same(q) && o.r1 > 0 && o.c1 > 0 {
					out = append(out, o)
				}
			}
			return out, "", ""
		}
		if down && q.cols {
			break
		}
		if down {
			q.r1, q.r2, must, unclear = s.line(j, q.r1, q.r2, q.fr1, q.fr2, q.d1, q.d2, q.span, home, p.Row, rows)
		} else {
			q.c1, q.c2, must, unclear = s.line(j, q.c1, q.c2, q.fc1, q.fc2, q.e1, q.e2, q.span, home, p.Col, cols)
		}

	case "move":
		if q.sheet == s.sheet && !q.cols {
			in, over, n := 0, 0, (q.r2-q.r1+1)*(q.c2-q.c1+1)
			for r := q.r1; r <= q.r2; r++ {
				for c := q.c1; c <= q.c2; c++ {
					if s.has(q.sheet, r, c) {
						in++
					} else if s.pastes(q.sheet, r, c) {
						over++
					}
				}
			}
			was := q
			switch {
			case in == n:
				q.r1, q.r2, q.c1, q.c2 = q.r1+s.dr, q.r2+s.dr, q.c1+s.dc, q.c2+s.dc
			case over == n && home && !q.fr1 && q.d1 == 0:
				unclear = "its own row's cell was pasted over"
			case over == n && s.undone:
				unclear = "it reads a place that a move had left empty"
			case over == n:
				must = "what it reads was pasted over"
			case in+over > 0:
				unclear = "a range of which a part was moved or pasted over"
			}
			if j.fill && (!q.fr1 && q.r1-now.Row != was.r1-p.Row || !q.fr2 && q.r2-now.Row != was.r2-p.Row) {
				unclear = cmp.Or(unclear, "a fill's cells and what they read were moved apart, by rows")
			}
		} else if j.fill && !q.cols && now.Row != p.Row && !(q.fr1 && q.fr2) {
			unclear = "a fill's cells were moved to other rows, and read another sheet"
		}

	case "sort":
		by := now.Row - p.Row
		if !q.cols && s.parts(q) {
			all := j.fill && home // given to all of the rows that went elsewhere
			first, last := s.r2, s.r1
			for from, to := range s.perm {
				if from != to {
					all, first, last = all && rows[from], min(first, from), max(last, from)
				}
			}
			own := func(fixed bool, row, away int) bool {
				return !fixed && (home && row == p.Row && s.has(p.Sheet, p.Row, p.Col) || all && away != 0)
			}
			o := q.inOrder()
			end := func(row int) bool { return row <= first || row >= last }
			if a, b := own(q.fr1, q.r1, q.d1), own(q.fr2, q.r2, q.d2); !(a && b) && !(q.span && (a && (q.fr2 && end(q.r2)) || b && (q.fr1 && end(q.r1)))) {
				if must = "it reads some of the rows sorted, by their place"; j.typed {
					must, unclear = "", "a block written with each row's own words, reading some of the rows sorted"
				}
				return []jref{o}, must, unclear
			}
			if q.span && !all {
				unclear = "a range from the first or last row sorted to its own, not given to all of them"
			}
		}
		if by != 0 && j.fill && !home && !(q.fr1 && q.fr2) {
			return []jref{q}, "it reads another sheet row by row, and the rows are in another order", ""
		}
		if !s.has(p.Sheet, p.Row, p.Col) || q.cols || q.fr1 && q.fr2 {
			break
		}
		if j.fill {
			if by == 0 {
				break
			}
			if !q.fr1 && q.r1-p.Row != q.d1 || !q.fr2 && q.r2-p.Row != q.d2 {
				unclear = "lines came or went between a cell and what it reads, and then a sort"
			}
			if !q.fr1 {
				q.r1 += by
			}
			if !q.fr2 {
				q.r2 += by
			}
			if unclear == "" && (q.r1 < 1 || q.r2 < 1) {
				must = "it would read above the sheet"
			}
			q = q.inOrder()
			break
		}
		own1, own2 := !q.fr1 && q.r1 == p.Row, !q.fr2 && q.r2 == p.Row
		switch {
		case !home:
		case q.span && q.r1 <= s.r1 && q.r2 >= s.r2:
		case own1 && own2:
			q.r1, q.r2 = now.Row, now.Row
		case q.r2 < s.r1 || q.r1 > s.r2 || q.c2 < s.c1 || q.c1 > s.c2:
		case by == 0:
			unclear = "one cell alone that a sort left in its place, reading a sorted row"
		case (own1 || q.fr1) && (own2 || q.fr2):
			unclear = "one cell alone that a sort moved, with a range from a fixed row to its own"
		default:
			must = "one cell alone that a sort moved reads another of the sorted rows"
			if j.typed {
				must, unclear = "", "a block written with each row's own words, sorted, reading other rows"
			}
		}
	}
	if must != "" || unclear != "" {
		return []jref{q}, must, unclear
	}
	return []jref{q}, "", ""
}

// line is what lines put in or taken out do to one direction of a reference
// from a to b, in a cell on line p; fill are the lines of the same fill.
func (s jstep) line(j *jjob, a, b int, fa, fb bool, da, db int, span, home bool, p int, fill map[int]bool) (a2, b2 int, must, unclear string) {
	end := s.at + s.n // the first line after those
	if strings.HasSuffix(s.op, "in") {
		if a >= s.at {
			a += s.n
		}
		if b >= s.at {
			b += s.n
		}
		return a, b, "", ""
	}
	cols := strings.HasPrefix(s.op, "cols")
	after := func(x int) int {
		if x >= end {
			return x - s.n
		}
		return x
	}
	gone := func(x int) bool { return s.at <= x && x < end }
	among := func(from, to int) bool { // a line of the fill taken out, from and to included
		for x := max(from, s.at); x <= min(to, end-1); x++ {
			if fill[x] {
				return true
			}
		}
		return false
	}
	if span {
		if j.fill && home && (!fa && da != 0 || !fb && db != 0) && among(min(a, p), max(b, p)) {
			unclear = "a range that goes along with a fill, and lines of the fill gone from it"
		}
		if gone(a) && gone(b) {
			return a, b, "all of a range is gone", ""
		}
		if gone(a) {
			a = end
		}
		if gone(b) {
			b = s.at - 1
		}
		return after(a), after(b), "", unclear
	}
	if !gone(a) {
		if j.fill && home && !fa && (da > 1 || da < -1) {
			for x := s.at; x < end; x++ {
				if fill[x] && jbetween(x, p, a) {
					if cols {
						return after(a), after(b), "", "a fill across, and columns of it gone between a cell and what it reads"
					}
					return after(a), after(b), "lines of the fill are gone between a cell and what it reads", ""
				}
			}
		}
		return after(a), after(b), "", ""
	}
	if !j.fill || !home || fa || da != 1 && da != -1 || !fill[a] {
		return a, b, "what it reads is gone", ""
	}
	if cols {
		return a, b, "", "a fill across whose neighbour is gone"
	}
	if a-p != da {
		return a, b, "", "a neighbour that was away already is gone"
	}
	// A neighbour of the same fill: the next one left.
	first, last := a, a
	for x := range fill {
		first, last = min(first, x), max(last, x)
	}
	if da < 0 && gone(first-1) || da > 0 && gone(last+1) {
		return a, b, "", "all neighbours of a fill are gone, and the line before it too"
	}
	next := end
	if da < 0 {
		next = s.at - 1
	}
	if next < 1 {
		return a, b, "nothing is left to read", ""
	}
	return after(next), after(next), "", ""
}

// ---- A case

// A jcase is a workbook of so many rows, an earlier change, perhaps one between,
// and a later one; the changes as scripts.
type jcase struct {
	rows  int
	e     string
	third string
	l     string
	in    bool // the earlier change is put in under the later, not taken out
}

const (
	jwidth = 12 // columns of the sheet S, each with a header
	jrates = 6  // rows of the sheet T
)

var jbooks sync.Map

// jbook is the workbook: on S rows of name, price, qty, rate, a dropdown and a
// formula, then columns with only a header; on T some rates.
func jbook(rows int) *sheets.Workbook {
	if w, ok := jbooks.Load(rows); ok {
		return w.(*sheets.Workbook)
	}
	r := rand.New(rand.NewSource(int64(rows)))
	names := r.Perm(100)
	var s, t strings.Builder
	one := "one"
	if rows%2 == 0 { // what is right of it does not join the table
		one = ""
	}
	s.WriteString("name\tprice\tqty\trate\tpick\tcalc\t" + one + "\ttwo\tthree\tfour\tfive\tsix\n")
	for i := range rows {
		fmt.Fprintf(&s, "%s\t%d\t%d\t%d\tyes\t=B{r}*C{r}\t\t\t\t\t\t\n", jname(names[i]), 1+r.Intn(rows), 1+r.Intn(4), 100+r.Intn(900))
	}
	t.WriteString("rates\tlow\thigh\tcap\n")
	for i := range jrates {
		fmt.Fprintf(&t, "t%s\t%d\t%d\t%d\n", jname(i), 10+i, 20+i, 30+i)
	}
	w, err := sheets.New("Judge.xlsx")
	if err != nil {
		panic(err)
	}
	c, err := w.Run(sheets.Command{Words: []string{"write", "S!A1"}, Input: s.String()},
		sheets.Command{Words: []string{"write", "T!A1"}, Input: t.String()},
		sheets.Cmd("validate", fmt.Sprintf("S!E2:E%d", rows+1), "list", "yes,no"))
	if err != nil {
		panic(err)
	}
	jbooks.Store(rows, c.After)
	return c.After
}

// jname gives names that no one takes for a cell.
func jname(i int) string {
	return string([]byte{"bdfghklmnprstvz"[i%15], "aeiou"[i/15%5], "lnrs"[i/75%4]})
}

// A jfault is what the judge found wrong; kind is the same for faults alike.
type jfault struct{ kind, text string }

// A jverdict is what came of a case.
type jverdict struct {
	invalid string // it is no case: a command was refused to begin with
	faults  []jfault
	refused string // the reason given
	asked   string // why the rules ask for a refusal
	unclear string // what the rules leave open
	made    string // the commands it became
	a, b    *sheets.Workbook
}

// jplay makes the changes of a case, and the later one again.
func jplay(c jcase) (l, again *sheets.Change, refusal error, on *sheets.Workbook, steps []jstep, v jverdict) {
	no := func(what string, err error) { v.invalid = fmt.Sprint(what, ": ", err) }
	base := jbook(c.rows)
	es, err := sheets.Parse(c.e)
	if err != nil {
		no("earlier", err)
		return
	}
	e, err := base.Run(es...)
	if err != nil {
		no("earlier", err)
		return
	}
	at := base
	for _, cmd := range es {
		s, err := jstepOf(cmd.Words)
		if err != nil {
			no("earlier", err)
			return
		}
		if s.op == "sort" {
			one, err := at.Run(cmd)
			if err != nil {
				no("earlier", err)
				return
			}
			s.sorted(at, one.After)
			at = one.After
		} else if len(es) > 1 {
			one, err := at.Run(cmd)
			if err != nil {
				no("earlier", err)
				return
			}
			at = one.After
		}
		if s.op != "" {
			steps = append(steps, s)
		}
	}
	from, way := base, e.Way
	on = e.After
	if !c.in {
		from, on, way = e.After, base, e.Way.Back()
		slices.Reverse(steps)
		for i := range steps {
			steps[i] = steps[i].back()
		}
	}
	if c.third != "" {
		ms, err := sheets.Parse(c.third)
		if err != nil || len(ms) != 1 {
			no("between", err)
			return
		}
		m, err := from.Run(ms...)
		if err != nil {
			no("between", err)
			return
		}
		there, ok := jcommute(steps, ms[0].Words)
		if !ok {
			no("between", errors.New("it meets the earlier change"))
			return
		}
		want, err := on.Run(sheets.Cmd(there...))
		if err != nil {
			no("between", err)
			return
		}
		m2, err := m.Again(on, way)
		if err != nil {
			v.faults = append(v.faults, jfault{"the change between refused: " + jplain(err), err.Error()})
			return
		}
		if diff := jdiffer(want.After, m2.After); diff != "" {
			v.faults = append(v.faults, jfault{"the change between", fmt.Sprintf("made again as %v, should be %q: %s", m2.Commands, there, diff)})
			return
		}
		way, on, from = way.Along(m.Way, m2.Way), m2.After, m.After
	}
	ls, err := sheets.Parse(c.l)
	if err != nil {
		no("later", err)
		return
	}
	if l, err = from.Run(ls...); err != nil {
		no("later", err)
		return
	}
	again, refusal = l.Again(on, way)
	return
}

// jdiffer tells the first cell in which two workbooks differ.
func jdiffer(a, b *sheets.Workbook) string {
	if x, y := a.Sheets(), b.Sheets(); !slices.Equal(x, y) {
		return fmt.Sprintf("sheets %q and %q", x, y)
	}
	for _, s := range a.Sheets() {
		x, y := a.Used(s), b.Used(s)
		for _, p := range jeach(sheets.Area{Sheet: s, Row1: 1, Col1: 1, Row2: max(x.Row2, y.Row2), Col2: max(x.Col2, y.Col2)}) {
			if h, g := jholds(a.Cell(p)), jholds(b.Cell(p)); h != g {
				return fmt.Sprintf("%v holds %q, should %q", p, g, h)
			}
		}
	}
	return ""
}

func jholds(c sheets.Cell) string {
	if c.Formula != "" {
		return c.Formula
	}
	return c.String()
}

// jcommute takes a change between past the steps: the steps become those of the
// sheet with the change made, and the words those that make it after them. false
// where they meet, and it would have to be guessed what goes first.
func jcommute(steps []jstep, words []string) ([]string, bool) {
	m, err := jstepOf(words)
	if err != nil {
		return nil, false
	}
	words = slices.Clone(words)
	if m.op == "" { // a cell set
		p, ok := sheets.At(words[1])
		if ok {
			p, ok = jled(steps, p)
		}
		words[1] = p.String()
		return words, ok
	}
	if m.op != "rows in" && m.op != "cols in" && m.op != "rename" {
		return nil, false
	}
	down := m.op == "rows in"
	for i := range steps {
		s := &steps[i]
		if m.op == "rename" {
			if s.op == "rename" {
				return nil, false
			}
			if s.sheet == m.sheet {
				s.sheet = m.to
			}
			continue
		}
		if s.sheet != m.sheet {
			continue
		}
		if s.op == "rename" {
			m.sheet = s.to
			continue
		}
		shift := func(x int) int {
			if x >= m.at {
				return x + m.n
			}
			return x
		}
		clear := func(a, b int) bool { return m.at < a || m.at > b+1 }
		switch s.op {
		case "rows in", "cols in", "rows out", "cols out":
			if (s.op[:4] == "rows") != down {
				continue
			}
			out := s.op[5:] == "out"
			if m.at == s.at || out && !clear(s.at, s.at+s.n-1) {
				return nil, false
			}
			at := s.at
			s.at = shift(s.at)
			if m.at > at {
				if out {
					m.at -= s.n
				} else {
					m.at += s.n
				}
			}
		case "sort":
			if !down {
				if m.at <= s.c1 || m.at > s.c2 {
					return nil, false
				}
				if s.c2 += m.n; m.at <= s.edge {
					s.edge += m.n
				}
				continue
			}
			if !clear(s.r1, s.r2) {
				return nil, false
			}
			perm := map[int]int{}
			for a, b := range s.perm {
				perm[shift(a)] = shift(b)
			}
			s.r1, s.r2, s.perm = shift(s.r1), shift(s.r2), perm
		case "move":
			a, b, by := &s.r1, &s.r2, &s.dr
			if !down {
				a, b, by = &s.c1, &s.c2, &s.dc
			}
			if !clear(*a, *b) || !clear(*a+*by, *b+*by) {
				return nil, false
			}
			to := shift(*a + *by)
			*a, *b = shift(*a), shift(*b)
			*by = to - *a
		}
	}
	if m.op == "rename" {
		return words, true
	}
	a := sheets.Area{Sheet: m.sheet, Row1: m.at, Row2: m.at + m.n - 1, Col1: 1, Col2: sheets.MaxCols}
	if !down {
		a = sheets.Area{Sheet: m.sheet, Col1: m.at, Col2: m.at + m.n - 1, Row1: 1, Row2: sheets.MaxRows}
	}
	words[2] = jlines(a, down)
	return words, true
}

func jlines(a sheets.Area, down bool) string {
	sheet := strings.TrimSuffix(sheets.Place{Sheet: a.Sheet, Row: 1, Col: 1}.String(), "A1")
	if down {
		return fmt.Sprintf("%s%d:%d", sheet, a.Row1, a.Row2)
	}
	return fmt.Sprintf("%s%s:%s", sheet, jletters(a.Col1), jletters(a.Col2))
}

// jplain is a reason without the places in it, to count reasons alike.
func jplain(err error) string {
	s := err.Error()
	if i := strings.LastIndex(s, "\n"); i > 0 {
		s = s[:i]
	}
	if strings.HasPrefix(s, "=") {
		if _, why, ok := strings.Cut(s, " reads "); ok {
			s = "a formula reads " + why
		}
	}
	s = jrefs.ReplaceAllString(s, "@")
	return regexp.MustCompile(`[0-9]+`).ReplaceAllString(s, "0")
}

func jjudge(c jcase) jverdict {
	l, again, refusal, on, steps, v := jplay(c)
	if v.invalid != "" || len(v.faults) > 0 {
		return v
	}
	v.weigh(c, l, again, refusal, on, steps)
	return v
}

// jrule is a conditional format or a validation as one cell has it.
type jrule struct {
	id   int
	text string // as it reads for that cell
}

// jrulesOf lists what each cell of a sheet has. A formula is that of the upper
// left cell of all the rule's areas, as Excel has it.
func jrulesOf(w *sheets.Workbook, sheet string, cond bool) map[sheets.Place][]jrule {
	v, err := w.View(sheet)
	if err != nil {
		panic(err)
	}
	out := map[sheets.Place][]jrule{}
	add := func(id int, areas []sheets.Area, says string) {
		first := sheets.Place{Sheet: sheet, Row: sheets.MaxRows, Col: sheets.MaxCols}
		for _, a := range areas {
			first.Row, first.Col = min(first.Row, a.Row1), min(first.Col, a.Col1)
		}
		for _, a := range areas {
			a.Row2, a.Col2 = min(a.Row2, 200), min(a.Col2, 50) // far beyond any case
			for _, p := range jeach(a) {
				out[p] = append(out[p], jrule{id, jfill(says, first, p)})
			}
		}
	}
	if !cond {
		for i, r := range v.Validations {
			add(i, r.Areas, r.Rule)
		}
		return out
	}
	for i, r := range v.Rules {
		var areas []sheets.Area
		for _, ref := range strings.Fields(r.Area) {
			a, ok := sheets.Over("S!" + ref)
			if !ok {
				panic("the judge does not read " + ref)
			}
			a.Sheet = sheet
			areas = append(areas, a)
		}
		add(i, areas, r.Says)
	}
	return out
}

// reads tells whether a text is what the rules give the cell where it stands.
func (t *jcell) reads(text string) bool {
	frame, refs := jread(text, t.at)
	if frame != t.frame || len(refs) != len(t.refs) {
		return false
	}
	for i, q := range refs {
		if !slices.ContainsFunc(t.refs[i], q.same) {
			return t.or != "" && t.or == text
		}
	}
	return true
}

func (t *jcell) should() string {
	if t.refs == nil {
		return t.text
	}
	var refs []jref
	other := false
	for _, r := range t.refs {
		refs = append(refs, r[0])
		other = other || len(r) > 1
	}
	s := jwrite(t.frame, refs, t.at.Sheet)
	if other {
		s += " (or as many rows away)"
	}
	return s
}

// weigh holds what the later change became against what the rules give.
func (v *jverdict) weigh(c jcase, l, again *sheets.Change, refusal error, on *sheets.Workbook, steps []jstep) {
	v.a, v.b = l.Before, on
	var jobs []*jjob
	for _, cmd := range l.Commands {
		more, err := jjobsOf(cmd, l.Before)
		if err != nil {
			v.invalid = err.Error()
			return
		}
		v.asked = cmp.Or(v.asked, jstand(cmd.Words[0], more, l.Before, steps))
		jobs = append(jobs, more...)
	}
	fault := func(kind, format string, args ...any) {
		v.faults = append(v.faults, jfault{kind, fmt.Sprintf(format, args...)})
	}
	who := func(w *sheets.Workbook, p sheets.Place) string {
		name := jholds(w.Cell(sheets.Place{Sheet: p.Sheet, Row: p.Row, Col: 1}))
		return fmt.Sprintf("%v (%s, %s)", p, cmp.Or(name, "a row without a name"),
			cmp.Or(jholds(w.Cell(sheets.Place{Sheet: p.Sheet, Row: 1, Col: p.Col})), "a column without a header"))
	}

	// The judge's own reading of the later change has to be what it did.
	for _, j := range jobs {
		var rules map[sheets.Place][]jrule
		if j.what == "cond" || j.what == "dropdown" || j.what == "source" {
			rules = jrulesOf(l.After, j.cells[0].was.Sheet, j.what == "cond")
		}
		for _, t := range j.cells {
			got := ""
			switch j.what {
			case "formula":
				got = l.After.Cell(t.was).Formula
			case "cond", "dropdown", "source":
				for _, r := range rules[t.was] {
					got = r.text
				}
			default:
				continue
			}
			if strings.Contains(got, "#REF!") {
				v.invalid = "the later change copied a broken formula"
				return
			}
			if !t.reads(got) && !(j.group && got == t.text) {
				fault("the judge itself", "it reads %v as %q, and the workbook has %q", t.was, t.text, got)
				return
			}
		}
	}

	aim := map[sheets.Place]*jcell{} // the cells to be written, where they stand now
	kind := map[sheets.Place]*jjob{}
	open := func(why string) { v.unclear = cmp.Or(v.unclear, why) }
	alive, some := 0, false
	for _, j := range jobs {
		j.lead(steps)
		if j.vague != "" {
			open(j.vague)
		}
		if j.from != nil && j.from.gone != "" {
			open("the cell a copy takes from is gone")
		}
		for _, t := range j.cells {
			if j.copy && j.from == nil && j.col > 0 {
				if _, ok := jled(steps, sheets.Place{Sheet: t.was.Sheet, Row: t.was.Row, Col: j.col}); !ok && t.gone == "" {
					open("a cell a copy takes from is gone")
				}
			}
			if t.gone != "" {
				if len(l.Commands) == 1 && (j.what == "value" && j.from == nil && l.Commands[0].Words[0] == "copy" && t.text != "" || l.Commands[0].Words[0] == "write") && !strings.HasPrefix(t.text, "=") {
					blank := true
					for c := 1; c <= l.Before.Used(t.was.Sheet).Col2; c++ {
						blank = blank && l.Before.Cell(sheets.Place{Sheet: t.was.Sheet, Row: t.was.Row, Col: c}).String() == ""
					}
					// All of its row, whatever took the cell first.
					if _, ok := jled(steps, sheets.Place{Sheet: t.was.Sheet, Row: t.was.Row, Col: 1}); blank && !ok {
						v.asked = cmp.Or(v.asked, fmt.Sprintf("%v: a row of its own that it wrote is gone", t.was))
					}
				}
				if !j.fill && !j.typed && len(jobs) > 1 || slices.ContainsFunc(steps, func(s jstep) bool { return s.op == "move" }) {
					some = true
				}
				continue
			}
			alive++
			aim[t.at], kind[t.at] = t, j
			if j.copy && j.what == "formula" {
				// Rule 9 has a copy give what it gives there; the others lead
				// what the cell read. Where that is not the same, both pass.
				from := t.at
				if j.from != nil {
					from = j.from.at
				} else {
					from.Col = 0
					if p, ok := jled(steps, sheets.Place{Sheet: t.was.Sheet, Row: t.was.Row, Col: j.col}); ok {
						from = p
					}
				}
				alike := t.reads("")
				if held := on.Cell(from).Formula; from.Col > 0 && held != "" {
					other := jfill(held, from, t.at)
					alike, t.or = t.reads(other), other
				}
				if t.must != "" {
					t.must, t.unclear = "", "a copied formula reads what is gone there"
				} else if t.unclear == "" && !alike {
					open("a copy gives something else there than what the cell read")
				}
			}
			if t.must = cmp.Or(t.must, t.stop); t.must != "" {
				v.asked = cmp.Or(v.asked, fmt.Sprintf("%s: %s", who(on, t.at), t.must))
			}
			if t.unclear != "" {
				open(t.unclear)
			}
		}
		if j.group || j.what == "source" {
			whole := map[int]bool{}
			lo, hi := sheets.MaxRows, 0
			cells, left, right := 0, sheets.MaxCols, 0
			for _, t := range j.cells {
				if t.gone == "" {
					whole[t.at.Row], lo, hi = true, min(lo, t.at.Row), max(hi, t.at.Row)
					cells, left, right = cells+1, min(left, t.at.Col), max(right, t.at.Col)
				}
			}
			if j.group && (len(whole) != hi-lo+1 || cells != len(whole)*(right-left+1)) {
				open("a rule about its cells together, and they no longer stand together")
			}
		}
	}
	parts := func(w *sheets.Workbook) bool {
		s := w.Sheets()[0]
		ids := map[int]bool{}
		for _, has := range jrulesOf(w, s, false) {
			for _, r := range has {
				ids[r.id] = true
			}
		}
		return len(ids) > 1
	}
	apart := jobs[0].what == "source" && (parts(l.Before) || parts(on))
	if apart {
		open("another list for a dropdown that is in several parts")
	}
	if jobs[0].what == "source" {
		for _, t := range jobs[0].cells { // a dropdown stays when its rows are sorted
			if t.gone == "" && len(jrulesOf(on, t.at.Sheet, false)[t.at]) == 0 {
				open("no dropdown where the cell stands now")
			}
		}
	}
	if alive == 0 {
		open("all cells a change is about are gone")
	} else if some {
		open("some of the cells a change is about are gone: named one by one, or pasted over")
	}
	if refusal != nil {
		v.refused = jplain(refusal)
		var e *sheets.Err
		if !errors.As(refusal, &e) {
			fault("refused, and not with an *Err", "%v", refusal)
		}
		if v.asked == "" && v.unclear == "" {
			fault("refused for nothing: "+v.refused, "it was refused, and the rules give an answer: %v", refusal)
		}
		return
	}
	for _, cmd := range again.Commands {
		v.made += cmd.String() + "\n"
	}
	if v.asked != "" {
		kind := v.asked[strings.LastIndex(v.asked, ": ")+2:]
		fault("not refused: "+kind, "it had to be refused, for %s", v.asked)
		return
	}

	// Which cells were not there: rules may cover those.
	was := map[sheets.Place]bool{}
	steps = slices.Clone(steps)
	for i := range steps {
		if jobs[0].apart && steps[i].op == "sort" {
			steps[i].c2 = steps[i].edge
		}
	}
	for _, s := range l.Before.Sheets() {
		u := l.Before.Used(s)
		for _, p := range jeach(sheets.Area{Sheet: s, Row1: 1, Col1: 1, Row2: u.Row2 + 12, Col2: u.Col2 + 6}) {
			if p, ok := jled(steps, p); ok {
				was[p] = true
			}
		}
	}

	if x, y := again.After.Sheets(), on.Sheets(); !slices.Equal(x, y) {
		fault("sheets", "the sheets are %q, and were %q", x, y)
		return
	}
	what := jobs[0].what
	for _, s := range on.Sheets() {
		x, y := again.After.Used(s), on.Used(s)
		area := sheets.Area{Sheet: s, Row1: 1, Col1: 1, Row2: max(x.Row2, y.Row2, 12) + 3, Col2: max(x.Col2, y.Col2) + 2}
		var rules, before map[sheets.Place][]jrule
		var view, viewOn *sheets.View
		notes := map[sheets.Place]string{}
		painted := map[sheets.Place]bool{}
		switch what {
		case "cond", "dropdown", "source":
			rules, before = jrulesOf(again.After, s, what == "cond"), jrulesOf(on, s, what == "cond")
		case "look", "note":
			view, _ = again.After.View(s)
			viewOn, _ = on.View(s)
			for _, n := range view.Notes {
				notes[n.Place] = n.Text
			}
		}
		if what == "cond" {
			view, _ = again.After.View(s)
			for p, seen := range view.Seen(area) {
				if len(seen.By) > 0 && jobs[0].group == false {
					painted[p] = seen.Fill == jpaint
				}
			}
		}
		together := map[int]bool{}
		for _, p := range jeach(area) {
			t, j := aim[p], kind[p]
			got, old := jholds(again.After.Cell(p)), jholds(on.Cell(p))
			if t != nil && t.unclear != "" {
				continue
			}
			if t != nil {
				switch j.what {
				case "formula":
					if got == old && !t.reads(got) {
						fault("left out: "+j.what, "%s was left out: it holds %q, should %q", who(on, p), got, t.should())
					} else if !t.reads(got) {
						fault("wrong: "+j.what, "%s holds %q, should %q", who(on, p), got, t.should())
					}
				case "value":
					if want := l.After.Cell(t.was).String(); got != want {
						fault("wrong: "+j.what, "%s holds %q, should %q", who(on, p), got, want)
					}
				case "empty":
					if got != "" {
						fault("left out: "+j.what, "%s holds %q, should be empty", who(on, p), got)
					}
				}
			}
			if (t == nil || j.what != "formula" && j.what != "value" && j.what != "empty") && got != old {
				fault("beside", "%s holds %q, and was not to be written: it held %q", who(on, p), got, old)
			}
			switch what {
			case "look":
				fill, had := view.Look(p.Row, p.Col).Fill, viewOn.Look(p.Row, p.Col).Fill
				if t != nil && fill != jlook {
					fault("left out: look", "%s was left out: its fill is %q", who(on, p), fill)
				} else if t == nil && fill != had {
					fault("beside: look", "%s has the fill %q, and was not to be touched", who(on, p), fill)
				}
			case "note":
				if (t != nil) != (notes[p] == jnote) {
					fault("wrong: note", "%s: its note is %q", who(on, p), notes[p])
				}
			case "cond", "dropdown":
				has := rules[p]
				if t == nil {
					if len(has) > len(before[p]) && was[p] {
						fault("beside: "+what, "%s has %q, and was not to have it", who(on, p), has[0].text)
					}
					break
				}
				if len(has) != 1 {
					texts := []string{}
					for _, r := range has {
						texts = append(texts, r.text)
					}
					fault(fmt.Sprintf("%d rules on a cell: %s", len(has), what), "%s has %d rules %q, should have one: %q", who(on, p), len(has), texts, t.should())
					break
				}
				if !t.reads(has[0].text) && !(j.group && has[0].text == t.text) {
					fault("wrong: "+what, "%s has %q, should have %q", who(on, p), has[0].text, t.should())
				}
				if ok, seen := painted[p]; seen && !ok {
					fault("wrong: paint", "%s is painted, and not in the rule's colour", who(on, p))
				}
				if j.group {
					together[has[0].id] = true
				}
			case "source":
				if apart {
					break
				}
				if len(before[p]) == 0 {
					if len(rules[p]) > 0 {
						fault("beside: source", "%s has a dropdown now", who(on, p))
					}
					break
				}
				// The whole dropdown gets the list, whichever cell named it.
				var any *jcell
				for _, t := range aim {
					any = t
				}
				if any != nil && (len(rules[p]) != 1 || !any.reads(rules[p][0].text)) {
					fault("wrong: source", "%s has %v, should have %q", who(on, p), rules[p], any.should())
				}
			}
		}
		if len(together) > 1 {
			fault("a rule about its cells together was split", "%q now counts in %d parts", jobs[0].cells[0].text, len(together))
		}
	}
}

// ---- How a fault is told

func (c jcase) tell(v jverdict) string {
	var b strings.Builder
	how := "taken out from under"
	if c.in {
		how = "put in under"
	}
	fmt.Fprintf(&b, "the change\n%s\n%s", jindent(c.e), how)
	fmt.Fprintf(&b, "\n%s\n", jindent(c.l))
	if c.third != "" {
		fmt.Fprintf(&b, "with this between them\n%s\n", jindent(c.third))
	}
	if v.made != "" {
		fmt.Fprintf(&b, "it became\n%s\n", jindent(v.made))
	}
	if v.a != nil {
		fmt.Fprintf(&b, "the sheet it was made on:\n%s\n", jsmall(v.a))
	}
	if v.b != nil {
		fmt.Fprintf(&b, "the sheet it is made on again:\n%s\n", jsmall(v.b))
	}
	for i, f := range v.faults {
		if i == 4 {
			fmt.Fprintf(&b, "and %d more", len(v.faults)-i)
			break
		}
		fmt.Fprintf(&b, "WRONG: %s\n", f.text)
	}
	return b.String()
}

func jindent(s string) string {
	return "    " + strings.ReplaceAll(strings.TrimSpace(s), "\n", "\n    ")
}

// jsmall is the first sheet, with the columns that hold something.
func jsmall(w *sheets.Workbook) string {
	s := w.Sheets()[0]
	u := w.Used(s)
	var lines []string
	for r := 1; r <= min(u.Row2, 16); r++ {
		line := fmt.Sprintf("%3d", r)
		for c := 1; c <= u.Col2; c++ {
			h := jholds(w.Cell(sheets.Place{Sheet: s, Row: r, Col: c}))
			if r == 1 {
				h = jletters(c) + " " + h
			}
			line += fmt.Sprintf(" %-9s", h)
		}
		lines = append(lines, strings.TrimRight(line, " "))
	}
	return strings.Join(lines, "\n")
}

// smaller are cases a little smaller than this one.
func (c jcase) smaller() (out []jcase) {
	add := func(change func(*jcase)) {
		d := c
		change(&d)
		out = append(out, d)
	}
	if c.third != "" {
		add(func(d *jcase) { d.third = "" })
	}
	if steps := strings.Split(c.e, "\n"); len(steps) > 1 {
		for i := range steps {
			add(func(d *jcase) { d.e = strings.Join(slices.Delete(slices.Clone(steps), i, i+1), "\n") })
		}
	}
	for _, rows := range []int{5, 8, c.rows - 1} {
		if rows >= 4 && rows < c.rows {
			add(func(d *jcase) { d.rows = rows })
		}
	}
	cmds, err := sheets.Parse(c.l)
	if err != nil || len(cmds) != 1 {
		return out
	}
	w, input := cmds[0].Words, cmds[0].Input
	with := func(input string, words ...string) {
		add(func(d *jcase) { d.l = sheets.Command{Words: words, Input: input}.String() })
	}
	if lines := strings.Split(strings.TrimSpace(input), "\n"); input != "" && len(lines) > 1 {
		with(strings.Join(lines[:len(lines)-1], "\n")+"\n", w...)
	}
	if w[0] == "set" && len(w) > 3 {
		for i := 1; i < len(w); i += 2 {
			with("", slices.Delete(slices.Clone(w), i, i+2)...)
		}
	}
	at := 1
	if w[0] == "copy" {
		at = 2
	}
	if a, ok := sheets.Over(w[at]); ok && input == "" && len(w) <= 4 && a.Row2 > a.Row1 {
		// A row less below, and above, where the formula is then the second row's.
		less := slices.Clone(w)
		b := a
		b.Row2--
		less[at] = b.String()
		with("", less...)
		less = slices.Clone(w)
		b = a
		b.Row1++
		less[at] = b.String()
		if at == 1 && len(w) > 2 && !strings.Contains(w[2], "{r") {
			first := sheets.Place{Sheet: a.Sheet, Row: a.Row1, Col: a.Col1}
			next := first
			next.Row++
			for i := 2; i < len(less); i++ {
				less[i] = jfill(less[i], first, next)
			}
		}
		with("", less...)
	}
	for i := 2; i < len(w); i++ {
		if head, sum, ok := strings.Cut(w[i], "="); ok && strings.Contains(sum, "+") && !strings.Contains(sum, "{r+") {
			terms := strings.Split(sum, "+")
			for k := range terms {
				less := slices.Clone(w)
				less[i] = head + "=" + strings.Join(slices.Delete(slices.Clone(terms), k, k+1), "+")
				with(input, less...)
			}
		}
	}
	return out
}

// jshrink finds the smallest case with a fault of the same kind.
func jshrink(c jcase, v jverdict) (jcase, jverdict) {
	kind := v.faults[0].kind
	for tries := 0; tries < 150; {
		found := false
		for _, d := range c.smaller() {
			tries++
			if w := jjudge(d); w.invalid == "" && len(w.faults) > 0 && w.faults[0].kind == kind {
				c, v, found = d, w, true
				break
			}
		}
		if !found {
			break
		}
	}
	return c, v
}

// ---- Fixed cases

// The sheet S of these: name, price, qty, rate, pick, calc (price*qty) in A to F,
// headers alone in G to L; five rows, 2 to 6. T: rates, low, high, cap; rows 2 to 7.
// want is each cell that is written, by hand, or "refused". Sorted by name, the
// third record (row 4) comes last, and those of rows 5 and 6 stand in 4 and 5.
var jfixed = []struct {
	name string
	e, l string
	in   bool
	want string
}{
	{"a row put in and taken out, under a fill", "rows insert S!4:4", "set S!G2:G7 =B2*2", false,
		"G2 =B2*2|G3 =B3*2|G4 =B4*2|G5 =B5*2|G6 =B6*2"},
	{"the same, put in", "rows insert S!4:4", "set S!G2:G6 =B2*2", true,
		"G2 =B2*2|G3 =B3*2|G5 =B5*2|G6 =B6*2|G7 =B7*2"},
	{"with {r}", "rows insert S!4:4", "set S!G2:G7 =B{r}*2", false,
		"G2 =B2*2|G3 =B3*2|G4 =B4*2|G5 =B5*2|G6 =B6*2"},
	{"a sort, and a fixed cell", "sort S!A2:L6 B:desc", "set S!G2:G6 =B2*2+$B$2", false,
		"refused"},
	{"a sort put in, and a fixed cell", "sort S!A2:L6 B:desc", "set S!G2:G6 =B2*2+$B$2", true,
		"refused"},
	{"a row taken out, and a fixed cell below it", "rows delete S!3:3", "set S!G2:G5 =B2*$B$5", false,
		"G2 =B2*$B$6|G4 =B4*$B$6|G5 =B5*$B$6|G6 =B6*$B$6"},
	{"a fixed cell that is gone", "rows insert S!4:4", "set S!G2:G7 =B2*$B$4", false, "refused"},
	{"a running total through a sort", "sort S!A2:L6 A", "set S!G2:G6 =G1+B2", false,
		"G2 =G1+B2|G3 =G2+B3|G4 =G3+B4|G5 =G4+B5|G6 =G5+B6"},
	{"a running total over a row taken out", "rows insert S!4:4", "set S!G2:G7 =G1+B2", false,
		"G2 =G1+B2|G3 =G2+B3|G4 =G3+B4|G5 =G4+B5|G6 =G5+B6"},
	{"over two of them", "rows insert S!4:5", "set S!G2:G8 =G1+B2", false,
		"G2 =G1+B2|G3 =G2+B3|G4 =G3+B4|G5 =G4+B5|G6 =G5+B6"},
	{"a running total under which a row is put in", "rows insert S!4:4", "set S!G2:G6 =G1+B2", true,
		"G2 =G1+B2|G3 =G2+B3|G5 =G3+B5|G6 =G5+B6|G7 =G6+B7"},
	{"from below", "rows insert S!4:4", "set S!G2:G7 =G3+B2", false,
		"G2 =G3+B2|G3 =G4+B3|G4 =G5+B4|G5 =G6+B5|G6 =G7+B6"},
	{"two rows away, and one between is gone", "rows insert S!4:4", "set S!G4:G7 =B2", false, "refused"},
	{"two rows away through a sort", "sort S!A2:L6 A", "set S!G2:G6 =B4", false,
		"G2 =B4|G3 =B5|G4 =B6|G5 =B7|G6 =B8"},
	{"a column put in and taken out", "cols insert S!C:C", "set S!H2:H6 =B2*D2", false,
		"G2 =B2*C2|G3 =B3*C3|G4 =B4*C4|G5 =B5*C5|G6 =B6*C6"},
	{"the column it reads is gone", "cols insert S!C:C", "set S!H2:H6 =B2*C2", false, "refused"},
	{"what it reads was moved to another column", "move S!B2:B6 S!K2", "set S!G2:G6 =K2*2", false,
		"G2 =B2*2|G3 =B3*2|G4 =B4*2|G5 =B5*2|G6 =B6*2"},
	{"a range, and a row in it gone", "rows insert S!4:4", "set S!G2:G7 =B2/SUM(B$2:B$7)", false,
		"G2 =B2/SUM(B$2:B$6)|G3 =B3/SUM(B$2:B$6)|G4 =B4/SUM(B$2:B$6)|G5 =B5/SUM(B$2:B$6)|G6 =B6/SUM(B$2:B$6)"},
	{"a range that grows down the fill, through a sort", "sort S!A2:L6 A", "set S!G2:G6 =SUM(B$2:B2)", false,
		"G2 =SUM(B$2:B2)|G3 =SUM(B$2:B3)|G4 =SUM(B$2:B4)|G5 =SUM(B$2:B5)|G6 =SUM(B$2:B6)"},
	{"all of a range gone", "rows insert S!4:5", "set S!H1 =SUM(B4:B5)", false, "refused"},
	{"one cell alone, its own row", "sort S!A2:L6 A", "set S!G4 =B4*2", false, "G5 =B5*2"},
	{"one cell alone, another row", "sort S!A2:L6 A", "set S!G4 =B3*2", false, "refused"},
	{"one cell alone, all of a column", "sort S!A2:L6 A", "set S!G4 =SUM(C2:C6)", false, "G5 =SUM(C2:C6)"},
	{"another sheet, renamed", "sheet rename T Rates", "set S!G2:G4 =B2*Rates!$B$3", false,
		"G2 =B2*T!$B$3|G3 =B3*T!$B$3|G4 =B4*T!$B$3"},
	{"another sheet, through a sort", "sort S!A2:L6 A", "set S!G2:G6 =T!B2", false,
		"refused"},
	{"another sheet's rows", "rows insert T!3:3", "set S!G2:G4 =$B2*T!$B$5", false,
		"G2 =$B2*T!$B$4|G3 =$B3*T!$B$4|G4 =$B4*T!$B$4"},
	{"a fill across", "sort S!A2:L6 B", "set S!G8:I8 =SUM(B2:B6)", false,
		"G8 =SUM(B2:B6)|H8 =SUM(C2:C6)|I8 =SUM(D2:D6)"},
	{"a copy down", "rows insert S!4:4", "copy S!F2 S!G2:G7", false,
		"G2 =C2*D2|G3 =C3*D3|G4 =C4*D4|G5 =C5*D5|G6 =C6*D6"},
	{"a constant", "rows insert S!4:4", "set S!G2:G7 5", false, "G2 5|G3 5|G4 5|G5 5|G6 5"},
	{"a constant, and rows come back", "rows delete S!3:4", "set S!G2:G4 5", false, "G2 5|G5 5|G6 5"},
	{"written with {r}", "rows insert S!4:4", "write S!G2 <<END\n=B{r}\n=B{r}\n=B{r}\n=B{r}\nEND", false,
		"G2 =B2|G3 =B3|G4 =B4"},
	{"a conditional format", "rows insert S!4:4", "cond S!B2:B7 =C2>3 fill=" + jpaint, false,
		"B2 =C2>3|B3 =C3>3|B4 =C4>3|B5 =C5>3|B6 =C6>3"},
	{"one with an operand, through a sort", "sort S!A2:L6 B", "cond S!B2:B6 '> =C2' fill=" + jpaint, false,
		"B2 > C2|B3 > C3|B4 > C4|B5 > C5|B6 > C6"},
	{"a dropdown", "rows insert T!3:3", "validate S!G2:G6 list =T!$A$2:$A$8", false,
		"G2 list =T!$A$2:$A$7|G3 list =T!$A$2:$A$7|G4 list =T!$A$2:$A$7|G5 list =T!$A$2:$A$7|G6 list =T!$A$2:$A$7"},
	{"a rule of its own", "rows insert S!4:4", "validate S!G2:G7 formula =G2<B2", false,
		"G2 formula =G2<B2|G3 formula =G3<B3|G4 formula =G4<B4|G5 formula =G5<B5|G6 formula =G6<B6"},
}

func TestJudgeFixed(t *testing.T) {
	for _, f := range jfixed {
		t.Run(f.name, func(t *testing.T) {
			t.Parallel()
			c := jcase{rows: 5, e: f.e, l: f.l, in: f.in}
			l, again, refusal, on, steps, v := jplay(c)
			if v.invalid != "" {
				t.Fatal(v.invalid)
			}
			v.weigh(c, l, again, refusal, on, steps)
			if v.unclear != "" {
				t.Errorf("the judge finds this unclear: %s", v.unclear)
			}

			// What is written here by hand and what the judge works out are to
			// be the same: it is held to the table as Again is.
			if (f.want == "refused") != (v.asked != "") {
				t.Fatalf("the judge is wrong: it asks for a refusal %q, and the table says %s", v.asked, f.want)
			}
			if f.want != "refused" {
				worked := []string{}
				for _, cmd := range l.Commands {
					jobs, _ := jjobsOf(cmd, l.Before)
					jstand(cmd.Words[0], jobs, l.Before, steps)
					for _, j := range jobs {
						j.lead(steps)
						for _, t := range j.cells {
							if t.gone == "" {
								worked = append(worked, strings.TrimPrefix(t.at.String(), "S!")+" "+t.should())
							}
						}
					}
				}
				hand := strings.Split(f.want, "|")
				slices.Sort(hand)
				slices.Sort(worked)
				if !slices.Equal(hand, worked) {
					t.Fatalf("the judge is wrong:\nit works out %q\nby hand       %q", worked, hand)
				}
			}
			if len(v.faults) > 0 {
				t.Errorf("%s", c.tell(v))
			}
		})
	}
}

// ---- Random cases

type jrand struct{ *rand.Rand }

func (r jrand) of(s ...string) string { return s[r.Intn(len(s))] }

// jearlier makes one to three steps on the workbook. where follows the columns.
func (r jrand) earlier(rows int) string {
	n := 1
	if k := r.Intn(10); k > 8 {
		n = 3
	} else if k > 5 {
		n = 2
	}
	var steps []jstep
	var lines []string
	last, wide := rows+1, jwidth
	main, side := "S", "T"
	col := func(c int) int { // where a column of S is now
		p := sheets.Place{Sheet: "S", Row: 3, Col: c}
		for _, s := range steps {
			if s.op != "sort" && !strings.HasPrefix(s.op, "rows") && !(s.op == "move" && s.dr != 0) {
				p, _ = s.cell(p)
			}
		}
		return p.Col
	}
	for range n {
		var line string
		some := 1 + r.Intn(3)
		switch k := r.Intn(20); {
		case k < 6:
			a, b := 2, last
			if r.Intn(4) == 0 && last > 5 {
				a += r.Intn(2)
				b -= r.Intn(3)
			}
			keys := ""
			for _, c := range r.Perm(4)[:1+r.Intn(2)] {
				keys += " " + jletters(col(1+c)) + r.of("", ":desc")
			}
			upto := wide
			if r.Intn(3) == 0 {
				upto = max(col(4), col(6)) // what holds something, and not what stands empty beside
			}
			line = fmt.Sprintf("sort %s!A%d:%s%d%s", main, a, jletters(upto), b, keys)
		case k < 10:
			at := 2 + r.Intn(last-1)
			line = fmt.Sprintf("rows insert %s!%d:%d", main, at, at+some-1)
			last += some
		case k < 13 && last > 5:
			some = min(some, last-4)
			at := 2 + r.Intn(last-some)
			line = fmt.Sprintf("rows delete %s!%d:%d", main, at, at+some-1)
			last -= some
		case k < 14:
			at := 2 + r.Intn(8)
			line = fmt.Sprintf("cols insert %s!%s:%s", main, jletters(at), jletters(at+some-1))
			wide += some
		case k < 15:
			at := 2 + r.Intn(8)
			line = fmt.Sprintf("cols delete %s!%s:%s", main, jletters(at), jletters(at))
			wide--
		case k < 16:
			at := 2 + r.Intn(jrates)
			line = fmt.Sprintf("rows %s %s!%d:%d", r.of("insert", "delete"), side, at, at)
		case k < 17:
			c := col(2 + r.Intn(3))
			a, b := 2, last
			if r.Intn(4) == 0 {
				b = 2 + r.Intn(last-1)
			}
			line = fmt.Sprintf("move %s!%s%d:%s%d %s!%s%d", main, jletters(c), a, jletters(c), b, main, jletters(wide-r.Intn(2)), a)
		case k < 18:
			a := 2 + r.Intn(last-2)
			b := min(last, a+some)
			line = fmt.Sprintf("move %s!A%d:%s%d %s!A%d", main, a, jletters(wide), b, main, last+3)
			last += 3 + b - a
		case k < 19:
			line = fmt.Sprintf("move %s!B2:B4 %s!F%d", side, side, 2+r.Intn(3))
		default:
			if main != "S" || side != "T" {
				continue
			}
			if r.Intn(2) == 0 {
				line, main = "sheet rename S 'Net sales'", "Net sales"
			} else {
				line, side = "sheet rename T Rates", "Rates"
			}
		}
		if main != "S" && !strings.HasPrefix(line, "sheet") {
			line = strings.ReplaceAll(line, "Net sales!", "Net_sales!")
			words := strings.Fields(line)
			for i, w := range words {
				if s, ref, ok := strings.Cut(w, "!"); ok && s == "Net_sales" {
					words[i] = "Net sales!" + ref
				}
			}
			for i, w := range words {
				words[i] = strings.Replace(w, "Net sales!", "'Net sales'!", 1)
			}
			line = sheets.Cmd(words...).String()
		}
		cmds, err := sheets.Parse(line)
		if err != nil {
			panic(line + ": " + err.Error())
		}
		s, err := jstepOf(cmds[0].Words)
		if err != nil {
			panic(err)
		}
		steps, lines = append(steps, s), append(lines, line)
	}
	if len(lines) == 0 {
		return "rows insert S!3:3"
	}
	return strings.Join(lines, "\n")
}

// jlater makes a later change on the workbook as it stands.
func (r jrand) later(w *sheets.Workbook) string {
	names := w.Sheets()
	s, t := names[0], names[1]
	on := func(sheet, ref string) string {
		return strings.TrimSuffix(sheets.Place{Sheet: sheet, Row: 1, Col: 1}.String(), "A1") + ref
	}
	u := w.Used(s)
	last := u.Row2
	col := map[string]string{}
	for c := 1; c <= u.Col2; c++ {
		col[w.Cell(sheets.Place{Sheet: s, Row: 1, Col: c}).String()] = jletters(c)
	}
	var reads, free []string
	for _, h := range []string{"price", "qty", "rate"} {
		// A column moved away leaves its header behind; both are read at times.
		if c := col[h]; c != "" {
			reads = append(reads, c)
		}
	}
	for _, h := range []string{"one", "two", "three", "four"} {
		if c := col[h]; c != "" {
			free = append(free, c)
		}
	}
	for c := 1; c <= u.Col2; c++ {
		if h := w.Cell(sheets.Place{Sheet: s, Row: 1, Col: c}).String(); h == "five" || h == "six" || h == "price" {
			if w.Cell(sheets.Place{Sheet: s, Row: 2, Col: c}).String() != "" {
				reads = append(reads, jletters(c))
			}
		}
	}
	if len(reads) == 0 || len(free) < 2 {
		return "set " + on(s, "A1") + " title"
	}
	to := r.of(free...)
	a, b := 2, last
	if r.Intn(3) == 0 {
		a += r.Intn(2)
		b -= r.Intn(3)
	}
	if b <= a {
		b = a + 1
	}

	// One part of a formula, for a cell in row n. braces: rows as {r}.
	part := func(n int, braces, other bool) string {
		row := func(by int) string {
			if !braces {
				return strconv.Itoa(max(1, n+by))
			}
			if by == 0 {
				return "{r}"
			}
			return fmt.Sprintf("{r%+d}", by)
		}
		c := r.of(reads...)
		dollar := r.of("", "", "$")
		fixed := strconv.Itoa(2 + r.Intn(last-1))
		k := r.Intn(22)
		if !other && k >= 6 && k < 11 {
			k = 0
		}
		switch {
		case k < 6:
			return dollar + c + row(0)
		case k < 8:
			return c + row(-1)
		case k < 9:
			return c + row(1)
		case k < 10:
			return c + row(2)
		case k < 11:
			if n > 3 {
				return c + row(-2)
			}
			return c + row(3)
		case k < 14:
			return dollar + c + "$" + fixed
		case k < 15:
			return fmt.Sprintf("SUM(%s$2:%s$%d)", c, c, last)
		case k < 16:
			return fmt.Sprintf("SUM(%s$%d:%s%s)", c, a, c, row(0))
		case k < 17:
			return fmt.Sprintf("SUM($%s:$%s)", c, c)
		case k < 18:
			return fmt.Sprintf("SUM(%s%s:%s%s)", c, row(0), c, row(0))
		case k < 20:
			return on(t, "$"+r.of("B", "C")+"$"+strconv.Itoa(2+r.Intn(jrates)))
		case k < 21:
			return fmt.Sprintf("SUM(%s)", on(t, "$C$2:$C$"+strconv.Itoa(1+jrates)))
		default:
			return on(t, "C"+row(0))
		}
	}
	formula := func(n int, braces, other bool) string {
		f := "=" + part(n, braces, other)
		for r.Intn(3) == 0 {
			f += "+" + part(n, braces, other)
		}
		return f
	}
	block := func(c string, a, b int) string { return on(s, fmt.Sprintf("%s%d:%s%d", c, a, c, b)) }
	cmd := func(words ...string) string { return sheets.Cmd(words...).String() }
	paint := "fill=" + jpaint
	switch k := r.Intn(40); {
	case k < 9:
		return cmd("set", block(to, a, b), formula(a, false, true))
	case k < 11:
		return cmd("set", block(to, a, b), formula(a, true, true))
	case k < 13: // a running total
		return cmd("set", block(to, a, b), fmt.Sprintf("=%s%d+%s%d", to, a-1, r.of(reads...), a))
	case k < 14: // across
		c := jcol(reads[0])
		return cmd("set", on(s, fmt.Sprintf("%s%d:%s%d", jletters(jcol(free[0])), last+2, jletters(jcol(free[0])+1), last+2)),
			fmt.Sprintf("=SUM(%s2:%s%d)", jletters(c), jletters(c), last))
	case k < 16: // a block
		return cmd("set", on(s, fmt.Sprintf("%s%d:%s%d", jletters(jcol(free[0])), a, jletters(jcol(free[0])+1), b)),
			fmt.Sprintf("=$%s%d*%s", reads[0], a, r.of("2", on(t, "B$3"), on(t, "$C$4"))))
	case k < 18:
		n := 2 + r.Intn(last-1)
		return cmd("set", on(s, to+strconv.Itoa(n)), formula(n, false, true))
	case k < 20:
		words := []string{"set"}
		for _, i := range r.Perm(last - 1)[:2+r.Intn(2)] {
			words = append(words, on(s, to+strconv.Itoa(2+i)), formula(2+i, false, r.Intn(3) == 0))
		}
		return cmd(words...)
	case k < 23:
		var in strings.Builder
		one := formula(a, true, true)
		for n := a; n <= b; n++ {
			fmt.Fprintf(&in, "%s\t%d\n", one, n)
		}
		at := jcol(free[0])
		return sheets.Command{Words: []string{"write", on(s, jletters(at)+strconv.Itoa(a))}, Input: in.String()}.String()
	case k < 25:
		var in strings.Builder
		for n := a; n <= b; n++ {
			fmt.Fprintf(&in, "=%s%d*2\n", reads[0], n)
		}
		return sheets.Command{Words: []string{"write", on(s, to+strconv.Itoa(a))}, Input: in.String()}.String()
	case k < 27:
		from := cmp.Or(col["calc"], reads[0])
		if r.Intn(3) == 0 {
			return cmd("copy", block(from, a, b), on(s, to+strconv.Itoa(a)))
		}
		return cmd("copy", on(s, from+strconv.Itoa(a)), block(to, a, b))
	case k < 29:
		return cmd("cond", block(reads[0], a, b), formula(a, false, true)+">3", paint)
	case k < 30:
		return cmd("cond", block(reads[0], a, b), r.of("> ", "<= ")+formula(a, false, true), paint)
	case k < 31:
		return cmd("cond", block(reads[0], a, b), r.of("> 3", "= 2"), paint)
	case k < 32:
		return cmd("cond", block(reads[0], a, b), r.of("top 3", "above average", "duplicates"), paint)
	case k < 33:
		return cmd("validate", block(to, a, b), "list", "="+on(t, fmt.Sprintf("$A$2:$A$%d", 3+r.Intn(4))))
	case k < 34:
		return cmd("validate", block(to, a, b), "formula", formula(a, false, true)+">3")
	case k < 35:
		return cmd("validate", block(to, a, b), "whole", ">= "+formula(a, false, true))
	case k < 36:
		if c := col["pick"]; c != "" {
			return cmd("validate", on(s, c+strconv.Itoa(a)), "--source", "="+on(t, "$A$2:$A$5"))
		}
		return cmd("validate", block(to, a, b), "list", "a,b")
	case k < 37:
		return cmd("set", block(r.of(to, reads[0]), a, b), strconv.Itoa(700+r.Intn(99)))
	case k < 38:
		return cmd("style", block(r.of(to, reads[0]), a, b), "fill="+jlook)
	case k < 39:
		return cmd("note", on(s, r.of(to, reads[0])+strconv.Itoa(2+r.Intn(last-1))), jnote)
	default:
		return cmd("clear", block(reads[0], a, b))
	}
}

// between makes a change that comes between the two.
func (r jrand) between(w *sheets.Workbook) string {
	s, t := w.Sheets()[0], w.Sheets()[1]
	n := w.Used(s).Row2
	switch r.Intn(6) {
	case 0, 1:
		at := 2 + r.Intn(n+1)
		return sheets.Cmd("rows", "insert", jlines(sheets.Area{Sheet: s, Row1: at, Row2: at + r.Intn(2)}, true)).String()
	case 2:
		at := 2 + r.Intn(7)
		return sheets.Cmd("cols", "insert", jlines(sheets.Area{Sheet: s, Col1: at, Col2: at}, false)).String()
	case 3:
		return sheets.Cmd("sheet", "rename", t, "Third").String()
	case 4:
		at := 2 + r.Intn(jrates)
		return sheets.Cmd("rows", "insert", jlines(sheets.Area{Sheet: t, Row1: at, Row2: at}, true)).String()
	default:
		return sheets.Cmd("set", sheets.Place{Sheet: s, Row: 2 + r.Intn(n-1), Col: 3}.String(), "77").String()
	}
}

// pair makes a case; e is an earlier change to take rather than a random one.
func (r jrand) pair(e string) (jcase, bool) {
	c := jcase{rows: 5 + r.Intn(9), in: r.Intn(2) == 0}
	if r.Intn(25) == 0 {
		c.rows = 40
	}
	if c.e = e; e == "" {
		c.e = r.earlier(c.rows)
	}
	w := jbook(c.rows)
	if !c.in {
		cmds, err := sheets.Parse(c.e)
		if err != nil {
			panic(err)
		}
		change, err := w.Run(cmds...)
		if err != nil {
			return c, false
		}
		w = change.After
	}
	if r.Intn(5) == 0 {
		c.third = r.between(w)
		cmds, err := sheets.Parse(c.third)
		if err != nil {
			panic(err)
		}
		change, err := w.Run(cmds...)
		if err != nil {
			return c, false
		}
		w = change.After
	}
	c.l = r.later(w)
	return c, true
}

// A jtally counts what came of many cases, and keeps the smallest of each kind.
type jtally struct {
	sync.Mutex
	judged, no             int
	refused, invalid       map[string]int
	unclear, faults        map[string]int
	unclearCase, faultCase map[string]jcase
	faultVerdict           map[string]jverdict
}

func (y *jtally) add(c jcase, v jverdict) {
	y.Lock()
	if v.invalid != "" {
		y.no++
		y.invalid[jplain(errors.New(v.invalid))]++
		y.Unlock()
		return
	}
	y.judged++
	size := func(c jcase) int { return len(c.e+c.l+c.third)*10 + c.rows }
	if v.refused != "" {
		y.refused[v.refused]++
	}
	if v.unclear != "" && v.asked == "" {
		y.unclear[v.unclear]++
		if o, ok := y.unclearCase[v.unclear]; !ok || size(c) < size(o) {
			y.unclearCase[v.unclear] = c
		}
	}
	if len(v.faults) == 0 {
		y.Unlock()
		return
	}
	kind := v.faults[0].kind + ", " + strings.Fields(c.l)[0]
	y.faults[kind]++
	n := y.faults[kind]
	y.Unlock()
	if n > 3 { // enough of them made small
		return
	}
	c, v = jshrink(c, v)
	y.Lock()
	defer y.Unlock()
	if o, ok := y.faultCase[kind]; !ok || size(c) < size(o) {
		y.faultCase[kind], y.faultVerdict[kind] = c, v
	}
}

func jsorted[V any](m map[string]V) []string {
	keys := make([]string, 0, len(m))
	for k := range m {
		keys = append(keys, k)
	}
	slices.Sort(keys)
	return keys
}

// jmany judges so many random cases, side by side.
func jmany(t *testing.T, seed int64, pairs int, e string) *jtally {
	y := &jtally{refused: map[string]int{}, invalid: map[string]int{}, unclear: map[string]int{}, faults: map[string]int{},
		unclearCase: map[string]jcase{}, faultCase: map[string]jcase{}, faultVerdict: map[string]jverdict{}}
	if b, ok := debug.ReadBuildInfo(); ok && slices.Contains(b.Settings, debug.BuildSetting{Key: "-race", Value: "true"}) {
		pairs /= 15
	}
	const each = 50
	// Many small workbooks: at the usual pace half the time goes to collecting them.
	defer debug.SetGCPercent(debug.SetGCPercent(400))
	t.Run("pairs", func(t *testing.T) {
		for k := 0; k < pairs; k += each {
			t.Run(strconv.Itoa(k), func(t *testing.T) {
				t.Parallel()
				for i := k; i < min(k+each, pairs); i++ {
					r := jrand{rand.New(rand.NewSource(seed*1_000_003 + int64(i)))}
					if c, ok := r.pair(e); ok {
						y.add(c, jjudge(c))
					} else {
						y.add(c, jverdict{invalid: "the earlier change is refused"})
					}
				}
			})
		}
	})
	t.Logf("%d judged, %d no case", y.judged, y.no)
	for _, k := range jsorted(y.invalid) {
		t.Logf("no case, %d: %s", y.invalid[k], k)
	}
	for _, k := range jsorted(y.refused) {
		t.Logf("refused, %d: %s", y.refused[k], k)
	}
	for _, k := range jsorted(y.unclear) {
		t.Logf("the rules do not say, %d: %s\n%s", y.unclear[k], k, y.unclearCase[k].tell(jverdict{}))
	}
	return y
}

// TestJudgeRandom judges Again on random pairs of changes: SEED=n for others.
func TestJudgeRandom(t *testing.T) {
	seed := int64(1)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	y := jmany(t, seed, 2000, "")
	if !t.Failed() && y.judged < y.no*3 {
		t.Errorf("only %d of %d were cases", y.judged, y.judged+y.no)
	}
	for _, k := range jsorted(y.faults) {
		t.Errorf("%d times: %s (SEED=%d). The smallest:\n%s", y.faults[k], k, seed, y.faultCase[k].tell(y.faultVerdict[k]))
	}
}

// ---- The judge judged

// With an earlier change that moves nothing, there is nothing to find, and
// nothing to refuse.
func TestJudgeStill(t *testing.T) {
	y := jmany(t, 7, 400, "set S!C3 9")
	for _, k := range jsorted(y.faults) {
		t.Errorf("%d times: %s\n%s", y.faults[k], k, y.faultCase[k].tell(y.faultVerdict[k]))
	}
	if len(y.refused)+len(y.unclear) > 0 {
		t.Errorf("refused %v, unclear %v", y.refused, y.unclear)
	}
}

// Given wrong answers, the judge has to find them, whatever Again does today.
func TestJudgeFinds(t *testing.T) {
	for _, f := range []struct{ name, e, l, made, kind string }{
		{"rows read one too high", "rows insert S!4:4", "set S!G2:G7 =B2*2", "set S!G2:G3 =B2*2 S!G4:G6 =B2*2", "wrong: formula"},
		{"a fixed cell that went along", "sort S!A2:L6 B:desc", "set S!G2:G6 =SUM(B$2:B$6)", "set S!G2:G6 =SUM(B$3:B$6)", "wrong: formula"},
		{"a fixed cell of one row", "sort S!A2:L6 B:desc", "set S!G2:G6 =$B$2", "set S!G2:G6 =$B$2", "not refused: it reads some of the rows sorted, by their place"},
		{"a $ lost", "rows insert S!4:4", "set S!G2:G7 =$B2", "set S!G2:G6 =B2", "wrong: formula"},
		{"a cell left out", "rows insert S!4:4", "set S!G2:G7 =B2", "set S!G2:G5 =B2", "left out: formula"},
		{"a cell too many", "rows delete S!4:4", "set S!G2:G5 5", "set S!G2:G6 5", "beside"},
		{"a look too many", "rows delete S!4:4", "style S!G2:G5 fill=" + jlook, "style S!G2:G6 fill=" + jlook, "beside: look"},
		{"a note elsewhere", "rows insert S!3:3", "note S!G5 '" + jnote + "'", "note S!G5 '" + jnote + "'", "wrong: note"},
		{"a cell not cleared", "rows insert S!4:4", "clear S!B2:B7", "clear S!B2:B5", "left out: empty"},
		{"a test that slipped", "rows insert S!4:4", "cond S!B2:B7 =C2>3 fill=" + jpaint, "cond S!B2:B6 =C3>3 fill=" + jpaint, "wrong: cond"},
		{"a cell without its test", "rows insert S!4:4", "cond S!B2:B7 =C2>3 fill=" + jpaint, "cond S!B2:B5 =C2>3 fill=" + jpaint, "0 rules on a cell: cond"},
		{"a dropdown of another list", "rows insert T!3:3", "validate S!G2:G6 list =T!$A$2:$A$8", "validate S!G2:G6 list =T!$A$2:$A$8", "wrong: dropdown"},
		{"one that had to be refused", "rows insert S!4:4", "set S!G2:G7 =$B$4", "set S!G2:G6 =$B$4", "not refused: what it reads is gone"},
		{"one refused for nothing", "rows insert S!4:4", "set S!G2:G7 =B2*2", "", "refused for nothing: no"},
	} {
		t.Run(f.name, func(t *testing.T) {
			c := jcase{rows: 5, e: f.e, l: f.l}
			l, _, _, on, steps, v := jplay(c)
			if v.invalid != "" {
				t.Fatal(v.invalid)
			}
			var made *sheets.Change
			var refusal error = &sheets.Err{Err: errors.New("no")}
			if f.made != "" {
				cmds, err := sheets.Parse(f.made)
				if err != nil {
					t.Fatal(err)
				}
				if made, refusal = on.Run(cmds...); refusal != nil {
					t.Fatal(refusal)
				}
			}
			v.weigh(c, l, made, refusal, on, steps)
			if len(v.faults) == 0 || v.faults[0].kind != f.kind {
				t.Errorf("found %q, should find %q", v.faults, f.kind)
			}
		})
	}
}
