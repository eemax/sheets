package fuzz

import (
	"cmp"
	"fmt"
	"maps"
	"math/rand/v2"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A filter in use, and random edits under it: the other sequences judge that a
// filter stays where it is, these what it shows. The rows are kept here as a
// list, each with a number of its own, and judged by conditions written here
// and not in internal/filter. After every edit, with both editors:
//
//   - no edit but a filter's own hides a row or shows one, and what it hides is
//     never lost, deleted or sorted away;
//   - a filter's own judges every row, those put in and typed below too;
//   - SUBTOTAL(109) adds up the rows that show, SUM all of them;
//   - a refusal leaves the file as it was, and undo brings back what was;
//   - the file opens, and both editors leave the same.
type filterRow struct {
	id     string
	state  string
	units  float64
	hidden bool
}

type filterCond struct {
	column, text string
	shows        func(rows []filterRow) func(filterRow) bool
}

func each(f func(filterRow) bool) func([]filterRow) func(filterRow) bool {
	return func([]filterRow) func(filterRow) bool { return f }
}

// ranked shows the n largest, or smallest, ties and all.
func ranked(n int, bottom bool) func([]filterRow) func(filterRow) bool {
	return func(rows []filterRow) func(filterRow) bool {
		var all []float64
		for _, r := range rows {
			all = append(all, r.units)
		}
		slices.Sort(all)
		if bottom {
			limit := all[min(n, len(all))-1]
			return func(r filterRow) bool { return r.units <= limit }
		}
		limit := all[max(0, len(all)-n)]
		return func(r filterRow) bool { return r.units >= limit }
	}
}

var filterStates = []string{"Open", "Closed", "open", "Late", "Opened", ""}

func filterConds(rng *rand.Rand, rows []filterRow) filterCond {
	n := float64(rng.IntN(12))
	x := "" // a state there is: one no cell shows is refused
	for _, i := range rng.Perm(len(rows)) {
		x = cmp.Or(x, rows[i].state)
	}
	is := strings.EqualFold
	all := []filterCond{
		{"State", "in " + x + ", blank", each(func(r filterRow) bool { return is(r.state, x) || r.state == "" })},
		{"State", "<> open", each(func(r filterRow) bool { return !is(r.state, "open") })},
		{"State", "begins with OPEN", each(func(r filterRow) bool { return strings.HasPrefix(strings.ToLower(r.state), "open") })},
		{"State", "not blank", each(func(r filterRow) bool { return r.state != "" })},
		{"State", "= " + x, each(func(r filterRow) bool { return is(r.state, x) })},
		{"Units", fmt.Sprint("> ", n), each(func(r filterRow) bool { return r.units > n })},
		{"Units", fmt.Sprint("between ", n, " and ", n+4), each(func(r filterRow) bool { return r.units >= n && r.units <= n+4 })},
		{"Units", fmt.Sprint("< ", n, " or > ", n+3), each(func(r filterRow) bool { return r.units < n || r.units > n+3 })},
		{"Units", "top 3", ranked(3, false)},
		{"Units", "bottom 4", ranked(4, true)},
	}
	if x == "" {
		all = all[5:]
	}
	return all[rng.IntN(len(all))]
}

func judged(rows []filterRow, conds map[string]filterCond) []filterRow {
	out := slices.Clone(rows)
	for i := range out {
		out[i].hidden = false
	}
	for _, c := range conds {
		shows := c.shows(rows)
		for i := range out {
			out[i].hidden = out[i].hidden || !shows(out[i])
		}
	}
	return out
}

func sayRows(rows []filterRow) string {
	var b strings.Builder
	for _, r := range rows {
		mark := ""
		if r.hidden {
			mark = "-"
		}
		fmt.Fprintf(&b, "%s%s:%s:%g ", mark, r.id, r.state, r.units)
	}
	return b.String()
}

// readFiltered reads the rows back by their headers, and what the formulas say.
func readFiltered(t *testing.T, file string) (rows []filterRow, cols map[string]string, sub, sum float64) {
	t.Helper()
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Fatal(err)
	}
	s := wb.Sheets[0]
	at, cols := map[string]int{}, map[string]string{}
	for c := 1; c <= 9; c++ {
		x := s.Get(1, c)
		switch {
		case strings.HasPrefix(x.Formula, "SUBTOTAL"):
			sub = x.Num
		case strings.HasPrefix(x.Formula, "SUM"):
			sum = x.Num
		case x.Text != "":
			at[x.Text], cols[x.Text] = c, grid.ColName(c)
		}
	}
	for r := 2; ; r++ {
		id := s.Get(r, at["ID"])
		if id.IsEmpty() {
			break
		}
		row := filterRow{id: id.Text, state: s.Get(r, at["State"]).Text, hidden: s.RowHidden(r)}
		if at["Units"] > 0 {
			row.units = s.Get(r, at["Units"]).Num
		}
		rows = append(rows, row)
	}
	return rows, cols, sub, sum
}

func TestFilterEdits(t *testing.T) {
	sequences, steps := 24, 16
	if raceOn {
		sequences = 4
	}
	// Other sequences: SHEETS_FUZZ_FILTERS=1000 begins at the thousandth.
	first, _ := strconv.Atoi(os.Getenv("SHEETS_FUZZ_FILTERS"))
	dir, start := t.TempDir(), time.Now()
	did, refused := map[string]int{}, map[string]int{}
	for seq := range sequences {
		left := [2][]string{}
		for e, editor := range []string{"always", "never"} {
			left[e] = filterSequence(t, filepath.Join(dir, fmt.Sprintf("%d-%s.xlsx", seq, editor)), editor, uint64(first+seq), steps, did, refused)
		}
		if t.Failed() {
			return // the edits of the first are told
		}
		if !slices.Equal(left[0], left[1]) {
			t.Fatalf("sequence %d: the editors part:\n%s\n%s", first+seq, strings.Join(left[0], "\n"), strings.Join(left[1], "\n"))
		}
	}
	t.Logf("made %v, refused %v in %s", did, refused, time.Since(start).Round(time.Second))
	if raceOn || first > 0 {
		return
	}
	for _, k := range []string{"set", "insert", "delete", "append", "column in", "column out", "filter", "clear", "clear column", "reapply", "sort", "undo", "filtered column out"} {
		if did[k] < 4 {
			t.Errorf("%q was made %d times", k, did[k])
		}
	}
	if refused["sort"] < 4 || refused["delete"] < 4 {
		t.Errorf("under a filter, refused: %v", refused)
	}
}

// filterSequence makes one sequence of edits, and gives the rows after each.
func filterSequence(t *testing.T, file, editor string, seed uint64, steps int, did, refused map[string]int) (left []string) {
	rng := rand.New(rand.NewPCG(seed, 24))
	var made []string
	do := func(stdin string, args ...string) (int, string) {
		made = append(made, strings.Join(args, " ")+strings.TrimRight("\n"+stdin, "\n"))
		return run(editor, true, Edit{Args: append([]string{args[0], FileArg}, args[1:]...), Stdin: stdin}, file)
	}
	fail := func(format string, a ...any) {
		t.Helper()
		t.Errorf("sequence %d, editor %s: %s\nafter\n  %s", seed, editor, fmt.Sprintf(format, a...), strings.Join(made, "\n  "))
	}
	two := func(a, b string, rest ...string) (int, string) { // rows insert <file> …
		made = append(made, a+" "+b+" "+strings.Join(rest, " "))
		return run(editor, true, Edit{Args: append([]string{a, b, FileArg}, rest...)}, file)
	}
	table := seed%2 == 1
	var tsv strings.Builder
	tsv.WriteString("ID\tState\tUnits\tNote\n")
	next := 1
	for range 8 + rng.IntN(8) {
		fmt.Fprintf(&tsv, "r%d\t%s\t%d\tn\n", next, filterStates[rng.IntN(len(filterStates))], rng.IntN(16))
		next++
	}
	target := "Data"
	if code, said := do(tsv.String(), "write", "Data!A1", "--from", "tsv"); code != 0 {
		t.Fatal(said)
	}
	if table {
		target = "Orders"
		if code, said := two("table", "add", "Data!A1", "--name", "Orders"); code != 0 {
			t.Fatal(said)
		}
	}
	if code, said := do("", "set", "Data!G1", "=SUBTOTAL(109,C:C)", "Data!H1", "=SUM(C:C)"); code != 0 {
		t.Fatal(said)
	}
	conds := map[string]filterCond{}
	rows, _, _, _ := readFiltered(t, file)
	for range steps {
		was, cols, _, _ := readFiltered(t, file)
		wasConds := maps.Clone(conds)
		before, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		want := slices.Clone(was)
		anyHidden := slices.ContainsFunc(was, func(r filterRow) bool { return r.hidden })
		units := func(row int, r *filterRow) string { // typed with the rest of a new row, while there is the column
			if cols["Units"] == "" {
				r.units = 0
				return ""
			}
			return fmt.Sprintf(" Data!%s%d %g", cols["Units"], row, r.units)
		}
		var kind, said string
		var code int
		mayRefuse := false
		switch k := rng.IntN(26); {
		case k < 5: // a value typed, in a row hidden too
			kind = "set"
			i := rng.IntN(len(was))
			if rng.IntN(2) == 0 || cols["Units"] == "" {
				want[i].state = filterStates[rng.IntN(len(filterStates))]
				code, said = do("", "set", fmt.Sprintf("Data!%s%d", cols["State"], i+2), want[i].state)
			} else {
				want[i].units = float64(rng.IntN(16))
				code, said = do("", "set", fmt.Sprintf("Data!%s%d", cols["Units"], i+2), strconv.FormatFloat(want[i].units, 'f', -1, 64))
			}
		case k < 8: // a row put in, and filled at once
			kind = "insert"
			i := 1 + rng.IntN(len(was)-1)
			new := filterRow{id: fmt.Sprintf("r%d", next), state: "Open", units: float64(rng.IntN(16))}
			next++
			code, said = do(fmt.Sprintf("rows insert Data!%d\nset Data!%s%d %s Data!%s%d Open%s\n", i+2, cols["ID"], i+2, new.id, cols["State"], i+2, units(i+2, &new)), "do")
			want = slices.Insert(want, i, new)
		case k < 11 && len(was) > 5:
			kind = "delete"
			i := rng.IntN(len(was) - 2)
			n := 1 + rng.IntN(2)
			mayRefuse = slices.ContainsFunc(was[i:i+n], func(r filterRow) bool { return r.hidden })
			want = slices.Delete(want, i, i+n)
			code, said = two("rows", "delete", fmt.Sprintf("Data!%d:%d", i+2, i+1+n))
		case k < 13: // a row typed below
			kind = "append"
			new := filterRow{id: fmt.Sprintf("r%d", next), state: "Closed", units: float64(rng.IntN(16))}
			next++
			code, said = do(fmt.Sprintf("set Data!%s%d %s Data!%s%d Closed%s\n", cols["ID"], len(was)+2, new.id, cols["State"], len(was)+2, units(len(was)+2, &new)), "do")
			want = append(want, new)
		case k == 13 || k >= 24:
			if cols["Extra"] == "" && !table {
				kind = "column in"
				at := cols[[]string{"State", "Note"}[rng.IntN(2)]]
				code, said = do("cols insert Data!"+at+"\nset Data!"+at+"1 Extra\n", "do")
			} else if cols["Extra"] != "" {
				kind = "column out"
				code, said = two("cols", "delete", "Data!"+cols["Extra"])
			} else {
				continue
			}
		case k < 18:
			kind = "filter"
			c := filterConds(rng, was)
			if cols[c.column] == "" || strings.HasPrefix(c.text, "in ") && !slices.ContainsFunc(was, func(r filterRow) bool { return r.state == "" }) {
				continue // no cell is blank: refused, as a tick Excel's list does not have
			}
			args := []string{"filter", target, c.column + " " + c.text}
			if rng.IntN(5) == 0 {
				args, conds = append(args, "--replace"), map[string]filterCond{}
			}
			conds[c.column] = c
			want = judged(want, conds)
			code, said = do("", args...)
		case k == 18:
			kind, conds = "clear", map[string]filterCond{}
			want = judged(want, conds)
			code, said = do("", "filter", target, "--clear")
			mayRefuse = len(wasConds) == 0
		case k == 19:
			kind = "clear column"
			if len(conds) == 0 {
				continue
			}
			col := slices.Sorted(maps.Keys(conds))[0]
			delete(conds, col)
			want = judged(want, conds)
			code, said = do("", "filter", target, "--clear", col)
		case k == 20:
			kind = "reapply"
			if len(conds) == 0 {
				continue
			}
			want = judged(want, conds)
			code, said = do("", "filter", target, "--reapply")
		case k == 21:
			if cols["Units"] == "" {
				continue
			}
			kind, mayRefuse = "sort", anyHidden
			slices.SortStableFunc(want, func(a, b filterRow) int { return int(a.units - b.units) })
			code, said = do("", "sort", fmt.Sprintf("Data!A1:%s%d", cols["Note"], len(was)+1), "Units")
		case k == 22: // there and back
			kind = "undo"
			if code, said = do("", "set", "Data!"+cols["Note"]+"2", "again"); code == 0 {
				code, said = do("", "undo")
			}
		case k == 23 && cols["Units"] != "" && rng.IntN(3) == 0:
			kind = "filtered column out"
			_, judges := conds["Units"]
			delete(conds, "Units")
			for i := range want {
				want[i].units = 0
			}
			if judges {
				want = judged(want, conds)
			}
			code, said = two("cols", "delete", map[bool]string{true: "Orders[Units]", false: "Data!" + cols["Units"]}[table])
		default:
			continue
		}
		if code != 0 {
			after, _ := os.ReadFile(file)
			if !mayRefuse || string(after) != string(before) {
				fail("%s: exit %d, file changed %v: %s", kind, code, string(after) != string(before), said)
				return left
			}
			refused[kind]++
			conds, want = wasConds, was
		} else {
			did[kind]++
		}
		var sub, sum float64
		var now map[string]string
		rows, now, sub, sum = readFiltered(t, file)
		if g, w := sayRows(rows), sayRows(want); g != w {
			fail("%s (%v):\ngot  %s\nwant %s", kind, said, g, w)
			return left
		}
		var wantSub, wantSum float64
		for _, r := range rows {
			wantSum += r.units
			if !r.hidden {
				wantSub += r.units
			}
		}
		if now["Units"] != "" && (sub != wantSub || sum != wantSum) {
			fail("%s: SUBTOTAL %g and SUM %g, want %g and %g", kind, sub, sum, wantSub, wantSum)
			return left
		}
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		if vs := checkFile(data); len(vs) > 0 {
			fail("%s: %v", kind, vs)
			return left
		}
		left = append(left, kind+" "+sayRows(rows))
	}
	return left
}
