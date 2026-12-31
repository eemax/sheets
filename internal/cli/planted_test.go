package cli

import (
	"bytes"
	"encoding/json"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/diff"
	"github.com/eemax/sheets/internal/grid"
)

// A made-up table, kept apart from any workbook: its columns and rows are
// moved about, and what each cell held is known whatever became of its place.
type madeUp struct {
	cols []*madeCol
	rows []*madeRow
	next int // the next row's number
	// beside is another table on the sheet, right of a blank column: no sort of this one
	// moves its rows.
	beside []string
}

type madeCol struct {
	name string
	kind string      // key, kind, note, number, money, total (a formula)
	of   [2]*madeCol // what a total multiplies
}

type madeRow struct {
	id    int
	cells map[*madeCol]string
}

func (m *madeUp) fill(rng *rand.Rand, c *madeCol, id int) string {
	switch c.kind {
	case "key":
		return c.name + " no " + strconv.Itoa(id)
	case "kind":
		return []string{"North", "South", "East"}[rng.Intn(3)]
	case "note":
		return strings.Repeat("the same words at the start of every note, ", 4) + strconv.Itoa(rng.Intn(1000))
	case "number":
		return strconv.Itoa(1 + rng.Intn(60))
	case "money":
		return strconv.Itoa(100000000+rng.Intn(1000)*1000) + "." + strconv.Itoa(10*(1+rng.Intn(9))+1+rng.Intn(9))
	}
	return ""
}

func (m *madeUp) add(rng *rand.Rand, at int) {
	r := &madeRow{id: m.next, cells: map[*madeCol]string{}}
	m.next++
	for _, c := range m.cols {
		r.cells[c] = m.fill(rng, c, r.id)
	}
	m.rows = slices.Insert(m.rows, at, r)
}

func (m *madeUp) col(c *madeCol) int { return slices.Index(m.cols, c) + 1 }

// text is the table as write takes it; values gives what its formulas give
// in place of them.
func (m *madeUp) text(values bool) string {
	var b strings.Builder
	for i, c := range m.cols {
		if i > 0 {
			b.WriteByte('\t')
		}
		b.WriteString(c.name)
	}
	aside := func(line int) {
		if line < len(m.beside) && m.beside[line] != "" {
			b.WriteString("\t\t" + m.beside[line])
		}
		b.WriteByte('\n')
	}
	aside(0)
	for n, r := range m.rows {
		for i, c := range m.cols {
			if i > 0 {
				b.WriteByte('\t')
			}
			switch {
			case c.kind != "total":
				b.WriteString(r.cells[c])
			case values:
				x, _ := strconv.ParseFloat(r.cells[c.of[0]], 64)
				y, _ := strconv.ParseFloat(r.cells[c.of[1]], 64)
				b.WriteString(strconv.FormatFloat(x*y, 'f', -1, 64))
			default:
				fmt.Fprintf(&b, "=%s{r}*%s{r}", grid.ColName(m.col(c.of[0])), grid.ColName(m.col(c.of[1])))
			}
		}
		aside(n + 1)
	}
	for n := len(m.rows) + 1; n < len(m.beside); n++ {
		b.WriteString(strings.Repeat("\t", len(m.cols)-1))
		aside(n)
	}
	return b.String()
}

// planted is a cell changed: the row and column it is of (row nil: the
// heading), and what it held.
type planted struct {
	row      *madeRow
	col      *madeCol
	old, now string
}

// TestPlantedEditsAreNamed plants changes of what was typed among sorts, rows
// and columns added, removed, renamed and moved, and holds diff and check
// --against to name each, by its cell and what it held and holds, in a
// workbook and in CSV files. SEED=n for others, ROUNDS=n for more.
func TestPlantedEditsAreNamed(t *testing.T) {
	seed, rounds := int64(1), 60
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	if s := os.Getenv("ROUNDS"); s != "" {
		rounds, _ = strconv.Atoi(s)
	}
	dir := t.TempDir()
	run := func(stdin string, args ...string) (string, int) {
		var out, errs bytes.Buffer
		code := Main(args, strings.NewReader(stdin), &out, &errs)
		return out.String() + errs.String(), code
	}
	failed := 0
	// Rounds that once went wrong: a row whose key and value both changed, then a sort;
	// two rows as likely as each other, told apart by what changed least.
	var all []int64
	for _, once := range [][2]int64{{777, 200}, {5000, 5}, {1099, 255}} {
		all = append(all, once[0]*1_000_003+once[1])
	}
	for round := range int64(rounds) {
		all = append(all, seed*1_000_003+round)
	}
	for i, s := range all {
		if failed == 5 {
			break
		}
		round := int(s % 1_000_003) // of its seed
		rng := rand.New(rand.NewSource(s))
		m := &madeUp{}
		names := []string{"Label", "Units", "Cost", "Region", "Weight", "Price", "Notes", "Code"}
		kinds := []string{"key", "number", "money", "kind", "number", "money", "note", "key"}
		for i, name := range names {
			if i > 0 && i < 3 || i == 0 && round%5 > 0 || rng.Intn(2) == 0 { // some have no key
				m.cols = append(m.cols, &madeCol{name: name, kind: kinds[i]})
			}
		}
		number := func() (out []*madeCol) {
			for _, c := range m.cols {
				if c.kind == "number" || c.kind == "money" {
					out = append(out, c)
				}
			}
			return out
		}
		total := func(name string) *madeCol {
			ns := number()
			return &madeCol{name: name, kind: "total", of: [2]*madeCol{ns[rng.Intn(len(ns))], ns[rng.Intn(len(ns))]}}
		}
		if rng.Intn(2) == 0 {
			m.cols = append(m.cols, total("Amount"))
		}
		for n := 5 + rng.Intn(60); n > 0; n-- {
			m.add(rng, len(m.rows))
		}
		if round%3 == 0 {
			m.beside = append(m.beside, "Name\tQty")
			for n := range 4 + round%70 {
				m.beside = append(m.beside, fmt.Sprintf("beside %d\t%d", n, 2000+n*7%31))
			}
		}
		csv := rng.Intn(4) == 0
		before := m.text(csv)
		wasRow, wasCol := map[*madeRow]int{}, map[*madeCol]int{}
		for i, r := range m.rows {
			wasRow[r] = i + 2
		}
		for i, c := range m.cols {
			wasCol[c] = i + 1
		}
		var did []string
		var edits []planted
		touched := map[string]bool{}
		plantAt := func(c *madeCol, r *madeRow) {
			at := fmt.Sprintf("%p/%p", r, c)
			if c.kind == "total" || wasRow[r] == 0 || wasCol[c] == 0 || touched[at] {
				return
			}
			touched[at] = true
			p := planted{row: r, col: c, old: r.cells[c]}
			switch c.kind {
			case "number":
				p.now = strconv.Itoa(61 + rng.Intn(1000))
			case "money":
				// Five hundredths of a hundred million.
				p.now = p.old + strconv.Itoa(1+rng.Intn(8))
			case "note", "key":
				p.now = p.old + "x"
			default:
				p.now = "West"
			}
			r.cells[c] = p.now
			edits = append(edits, p)
			did = append(did, "edit "+c.name)
		}
		plant := func() { plantAt(m.cols[rng.Intn(len(m.cols))], m.rows[rng.Intn(len(m.rows))]) }
		acts := []func(){
			func() {
				c := m.cols[rng.Intn(len(m.cols))]
				if c.kind == "total" {
					return
				}
				down := rng.Intn(2) == 0
				slices.SortStableFunc(m.rows, func(x, y *madeRow) int {
					a, b := x.cells[c], y.cells[c]
					k := strings.Compare(a, b)
					if u, err := strconv.ParseFloat(a, 64); err == nil {
						if v, err := strconv.ParseFloat(b, 64); err == nil {
							k = int(max(-1, min(1, (u-v)*1e6)))
						}
					}
					if down {
						return -k
					}
					return k
				})
				did = append(did, "sort by "+c.name)
			},
			func() {
				at := rng.Intn(len(m.rows) + 1)
				for n := 1 + rng.Intn(3); n > 0; n-- {
					m.add(rng, at)
					if at+1 < len(m.beside) { // rows of the sheet, as Excel inserts them
						m.beside = slices.Insert(m.beside, at+1, "")
					}
				}
				did = append(did, "insert rows")
			},
			func() {
				at := rng.Intn(len(m.rows))
				if n := 1 + rng.Intn(2); len(m.rows) > 4*n && at+n <= len(m.rows) {
					m.rows = slices.Delete(m.rows, at, at+n)
					if at+1 < len(m.beside) {
						m.beside = slices.Delete(m.beside, at+1, min(at+1+n, len(m.beside)))
					}
					did = append(did, "delete rows")
				}
			},
			func() {
				c := total("Net " + strconv.Itoa(len(did)))
				m.cols = slices.Insert(m.cols, rng.Intn(len(m.cols)+1), c)
				did = append(did, "add a formula column")
			},
			func() {
				kind := []string{"number", "kind", "key"}[rng.Intn(3)]
				c := &madeCol{name: "New " + strconv.Itoa(len(did)), kind: kind}
				m.cols = slices.Insert(m.cols, rng.Intn(len(m.cols)+1), c)
				for _, r := range m.rows {
					r.cells[c] = m.fill(rng, c, r.id)
				}
				did = append(did, "add a column of "+kind)
			},
			func() {
				k := rng.Intn(len(m.cols))
				c := m.cols[k]
				for _, o := range m.cols {
					if o.of[0] == c || o.of[1] == c {
						return
					}
				}
				if len(m.cols) > 3 && len(number()) > 1 {
					m.cols = slices.Delete(m.cols, k, k+1)
					did = append(did, "delete "+c.name)
				}
			},
			func() {
				c := m.cols[rng.Intn(len(m.cols))]
				if at := fmt.Sprintf("%p", c); wasCol[c] > 0 && c.kind != "total" && !touched[at] {
					touched[at] = true
					p := planted{col: c, old: c.name, now: "Renamed " + strconv.Itoa(len(did))}
					did = append(did, "rename "+c.name)
					c.name = p.now
					edits = append(edits, p)
				}
			},
			func() {
				k := rng.Intn(len(m.cols))
				c := m.cols[k]
				m.cols = slices.Delete(m.cols, k, k+1)
				m.cols = slices.Insert(m.cols, rng.Intn(len(m.cols)+1), c)
				did = append(did, "move "+c.name)
			},
		}
		for n := rng.Intn(5); n > 0; n-- {
			acts[rng.Intn(len(acts))]()
		}
		plant()
		for n := rng.Intn(5); n > 0; n-- {
			if rng.Intn(2) == 0 {
				plant()
			} else {
				acts[rng.Intn(len(acts))]()
			}
		}
		if len(m.beside) > 0 && round%2 == 0 { // a row that is all another, in a table sorted beside one that stays
			r := m.rows[rng.Intn(len(m.rows))]
			for _, c := range m.cols {
				plantAt(c, r)
			}
			acts[0]()
		}
		after := m.text(csv)
		ext := map[bool]string{true: ".csv", false: ".xlsx"}[csv]
		a, b := filepath.Join(dir, fmt.Sprintf("a%d%s", i, ext)), filepath.Join(dir, fmt.Sprintf("b%d%s", i, ext))
		for _, w := range [][2]string{{a, before}, {b, after}} {
			if csv {
				if err := os.WriteFile(w[0], []byte(strings.ReplaceAll(strings.ReplaceAll(w[1], ",", ";"), "\t", ",")), 0o644); err != nil {
					t.Fatal(err)
				}
			} else if out, code := run(w[1], "write", w[0], "D!A1"); code != 0 {
				t.Fatalf("write: %s", out)
			}
		}
		type cell struct{ was, old, now string }
		got := map[string]map[string]cell{"diff": {}, "check": {}}
		out, code := run("", "--json", "diff", a, b, "--limit", "0", "--exit-code")
		var d diffResult
		if err := json.Unmarshal([]byte(out), &d); err != nil {
			t.Fatalf("seed %d: diff: %v\n%s", s, err, out)
		}
		if changed := before != after; changed == d.Same || changed != (code == 1) {
			t.Errorf("round %d: diff says same: %v, exit %d", round, d.Same, code)
		}
		var gaps []diff.Gap
		for _, sh := range d.Sheets {
			for _, c := range sh.Cells {
				got["diff"][c.Cell] = cell{c.OldCell, c.Old, c.New}
			}
			gaps = append(gaps, sh.NotCompared...)
		}
		out, _ = run("", "--json", "check", b, "--against", a)
		var said struct {
			againstResult
			Findings json.RawMessage `json:"findings"` // written alone: a severity is not read back
		}
		if err := json.Unmarshal([]byte(out), &said); err != nil {
			t.Fatalf("seed %d: check: %v\n%s", s, err, out)
		}
		r := said.againstResult
		typed := 0
		for _, c := range r.Changed {
			_, at, _ := strings.Cut(c.Cell, "!")
			got["check"][at] = cell{c.Was, c.Before, c.After}
			if c.Kind != "formula" {
				typed++
			}
		}
		want := 0
		if len(r.Unexplained)+len(r.NotCompared)+len(gaps) > 0 {
			t.Errorf("round %d (%s): unexplained %+v, not compared %+v %+v", round, strings.Join(did, ", "), r.Unexplained, r.NotCompared, gaps)
		}
		bad := false
		report := func(format string, args ...any) { bad = true; t.Errorf(format, args...) }
		texts := map[string]string{}
		texts["diff"], _ = run("", "diff", a, b)
		texts["check"], _ = run("", "check", b, "--against", a)
		changedIn := map[*madeRow]int{}
		for _, p := range edits {
			changedIn[p.row]++
		}
		kept := 0 // the columns there were, and still are
		for _, c := range m.cols {
			if wasCol[c] > 0 {
				kept++
			}
		}
		hasKey := slices.ContainsFunc(m.cols, func(c *madeCol) bool { return c.kind == "key" && wasCol[c] > 0 })
		inLines := func(ls []diff.Lines, n int) bool {
			return slices.ContainsFunc(ls, func(l diff.Lines) bool { return n >= l.From && n <= l.To })
		}
		shown := map[string]func(added bool, row int, holds string, cut bool) bool{
			"diff": func(added bool, row int, holds string, cut bool) bool {
				for _, l := range map[bool][]diff.Lines{true: d.Sheets[0].RowsAdded, false: d.Sheets[0].RowsRemoved}[added] {
					if row >= l.From && row <= l.To {
						all := append([]string{l.Content}, l.Rest...)
						if row-l.From >= len(all) {
							return false
						}
						text := all[row-l.From]
						return cut || strings.Contains(text, holds) || strings.HasSuffix(text, "…") // it says that there is more
					}
				}
				return false
			},
			"check": func(added bool, row int, holds string, _ bool) bool {
				for _, e := range r.Structure {
					for _, h := range e.Holds {
						if strings.HasPrefix(e.Change, "row") && strings.HasSuffix(e.Change, map[bool]string{true: "added", false: "removed"}[added]) &&
							strings.Trim(h.At[strings.LastIndexAny(h.At, "!:")+1:], "ABCDEFGHIJKLMNOPQRSTUVWXYZ") == strconv.Itoa(row) && strings.Contains(h.Holds, holds) {
							return true
						}
					}
				}
				return false
			},
		}
		// Whether a column still says which row is which: not one that holds three
		// words, nor one that is told as gone, and another as come.
		tells := slices.ContainsFunc(m.cols, func(c *madeCol) bool {
			return wasCol[c] > 0 && c.kind != "kind" && c.kind != "total" && len(d.Sheets) > 0 && !inLines(d.Sheets[0].ColsRemoved, wasCol[c])
		})
		for _, p := range edits {
			row, was := 1, 1
			if p.row != nil {
				row, was = slices.Index(m.rows, p.row)+2, wasRow[p.row]
			}
			if row == 1 && p.row != nil || m.col(p.col) == 0 {
				continue // its row or column went after it
			}
			want++
			at, from := grid.CellName(row, m.col(p.col)), grid.CellName(was, wasCol[p.col])
			for how, cells := range got {
				c, ok := cells[at]
				if !ok && touched[fmt.Sprintf("%p", p.col)] && inLines(d.Sheets[0].ColsAdded, m.col(p.col)) && inLines(d.Sheets[0].ColsRemoved, wasCol[p.col]) {
					// A column under another heading, some of its values others too: told as
					// gone, and another as come.
					if strings.Contains(texts["check"], ": 0 ") {
						report("round %d: 0 changed, though columns are only in one version", round)
					}
					continue
				}
				paired := false // the old row with another one, and named so, cell by cell
				for at, c := range cells {
					if c.was != "" {
						at = c.was
					}
					paired = paired || strings.TrimLeft(at, "ABCDEFGHIJKLMNOPQRSTUVWXYZ") == strconv.Itoa(was)
				}
				comma := map[bool]string{true: ";", false: ","}[csv]
				old, now := strings.ReplaceAll(p.old, ",", comma), strings.ReplaceAll(p.now, ",", comma)
				if !ok && p.row != nil && (!hasKey || paired || changedIn[p.row]*2 >= kept) && len(d.Sheets) > 0 && inLines(d.Sheets[0].RowsAdded, row) {
					// Most of the row is another, or nothing but its place (or the table
					// beside it) told which it was: it is told as a new one, and both
					// versions of it are shown.
					if paired {
						continue
					}
					for _, side := range []struct {
						added bool
						row   int
						holds string
					}{{false, was, old}, {true, row, now}} {
						if !shown[how](side.added, side.row, side.holds, p.col.kind == "note") {
							report("round %d (%s): %s does not show row %d (added: %v) with its %q", round, strings.Join(did, ", "), how, side.row, side.added, side.holds)
						}
					}
					if strings.Contains(texts["check"], ": 0 ") {
						report("round %d: 0 changed, though rows are only in one version", round)
					}
					continue
				}
				unquote := func(s string) string {
					if u, err := strconv.Unquote(s); err == nil {
						return u
					}
					return s
				}
				if ok && !tells && slices.ContainsFunc(did, func(act string) bool { return strings.HasPrefix(act, "sort") }) && unquote(c.now) == now {
					continue // compared place by place
				}
				if ok && p.row != nil && changedIn[p.row]*2 > kept && c.was != from && unquote(c.now) == now &&
					len(d.Sheets) > 0 && inLines(d.Sheets[0].RowsRemoved, was) && shown[how](false, was, old, p.col.kind == "note") {
					continue // most of the row is another: it is told beside a neighbour that went, and itself as gone
				}
				if !ok || unquote(c.old) != old || unquote(c.now) != now || c.was != "" && c.was != from {
					report("round %d (%s): %s does not name %s (was %s) %q → %q, but %+v", round, strings.Join(did, ", "), how, at, from, p.old, p.now, c)
				}
				if len(cells) <= againstListed && !strings.Contains(texts[how], at) {
					report("round %d (%s): the text of %s does not name %s", round, strings.Join(did, ", "), how, at)
				}
			}
		}
		if want > 0 && (len(d.Sheets) == 0 || strings.Contains(texts["check"], ": 0 inputs changed") || strings.Contains(texts["check"], ": 0 values changed")) {
			report("round %d: called unchanged", round)
		}
		if typed != want && !csv && !bad {
			t.Logf("round %d (%s): %d typed values changed, %d told", round, strings.Join(did, ", "), want, typed)
		}
		if bad {
			failed++
			t.Logf("not compared: %+v %+v\nbefore:\n%s\nafter:\n%s\ndiff:\n%s\ncheck:\n%s", gaps, r.NotCompared, before, after, texts["diff"], texts["check"])
		}
	}
}
