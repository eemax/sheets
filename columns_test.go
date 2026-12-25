package sheets_test

import (
	"fmt"
	"math/rand"
	"os"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets"
)

// Formulas that look through a whole column in every row are right after every change of a
// held workbook: a value typed among what they look through, rows put in and taken out, a
// sort, a change taken back. What is right is worked out here, from the values and the
// ranges the formulas name, and knows nothing of the calculator. SEED=n ROUNDS=n for others.
func TestLookingThroughColumnsHeld(t *testing.T) {
	seed, rounds := int64(1), 12
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	if s := os.Getenv("ROUNDS"); s != "" {
		rounds, _ = strconv.Atoi(s)
	}
	if sheets.RaceSlow > 1 {
		rounds = min(rounds, 3)
	}
	made := map[string]int{}
	for round := range int64(rounds) {
		r := rand.New(rand.NewSource(seed*1_000_003 + round))
		rows := 40 + r.Intn(160)
		last := rows + 1
		var in strings.Builder
		in.WriteString("Key\tGroup\tUnits\tRepeated\tTimes\tSo far\tOf group\tFound\tSmaller\n")
		for row := 2; row <= last; row++ {
			all := func(c string) string { return fmt.Sprintf("$%s$2:$%s$%d", c, c, last) }
			fmt.Fprintf(&in, "%s\t%s\t%d", aKey(r), aGroup(r), r.Intn(90))
			for _, f := range []string{
				fmt.Sprintf(`IF(MATCH(A%d,%s,0)=ROW()-1,"No","Yes")`, row, all("A")), fmt.Sprintf("COUNTIF(%s,A%d)", all("A"), row),
				fmt.Sprintf("SUM($C$2:C%d)", row), fmt.Sprintf("SUMIFS(%s,%s,B%d)", all("C"), all("B"), row),
				fmt.Sprintf("VLOOKUP(A%d,$A$2:$C$%d,3,FALSE)", row, last), fmt.Sprintf(`COUNTIF(%s,"<"&C%d)`, all("C"), row)} {
				in.WriteString("\t=" + f)
			}
			in.WriteString("\n")
		}
		w, err := sheets.New("Book.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		c, err := w.Run(sheets.Command{Words: []string{"write", "Sheet1!A1"}, Input: in.String()})
		if err != nil {
			t.Fatal(err)
		}
		if out := right(c.After); out != "" {
			t.Fatalf("round %d (SEED=%d), as it was written: %s", round, seed, out)
		}
		h := sheets.NewHistory(c.After)
		var done []string
		for range 10 {
			now := h.Now()
			used := now.Used("Sheet1").Row2
			row := 2 + r.Intn(used-1)
			var cmds []sheets.Command
			switch r.Intn(7) {
			case 0, 1:
				cmds = append(cmds, sheets.Cmd("set", fmt.Sprintf("Sheet1!A%d", row), aKey(r)))
			case 2:
				cmds = append(cmds, sheets.Cmd("set", fmt.Sprintf("Sheet1!C%d", row), strconv.Itoa(r.Intn(90))), sheets.Cmd("set", fmt.Sprintf("Sheet1!B%d", row), aGroup(r)))
			case 3:
				cmds = append(cmds, sheets.Cmd("rows", "insert", fmt.Sprintf("Sheet1!%d", row)), sheets.Cmd("set", fmt.Sprintf("Sheet1!A%d", row), aKey(r)), sheets.Cmd("set", fmt.Sprintf("Sheet1!C%d", row), "7"))
			case 4:
				cmds = append(cmds, sheets.Cmd("rows", "delete", fmt.Sprintf("Sheet1!%d", row)))
			case 5:
				cmds = append(cmds, sheets.Cmd("sort", "Sheet1", []string{"Key", "Units"}[r.Intn(2)]))
			case 6: // some change is taken back, or made again
				if n := len(h.Changes()); n > 0 {
					i := r.Intn(n)
					to, err := h.Without(i)
					if r.Intn(3) == 0 {
						to, err = h.With(i)
					}
					if err != nil {
						continue // what came after it stands on it
					}
					h = to
					made["taken back"]++
					done = append(done, fmt.Sprintf("without or with %d", i))
				}
			}
			if cmds != nil {
				c, err := now.Run(cmds...)
				if err != nil {
					continue // a sort may refuse what it would break
				}
				if h, err = h.Then(c); err != nil {
					t.Fatal(err)
				}
				done = append(done, fmt.Sprint(cmds))
				made[strings.Join(cmds[0].Words[:min(2, len(cmds[0].Words))], " ")[:4]]++
			}
			if out := right(h.Now()); out != "" {
				t.Fatalf("round %d (SEED=%d), after %s:\n%s", round, seed, strings.Join(done, "\n"), out)
			}
		}
	}
	t.Log(made)
	if sheets.RaceSlow == 1 && rounds >= 12 && (made["set "] < 10 || made["rows"] < 10 || made["sort"] < 4 || made["taken back"] < 4) {
		t.Error("too little was done to tell")
	}
}

func aKey(r *rand.Rand) string {
	return fmt.Sprintf([]string{"Item %d", "item %d", "%d", "k%d-x"}[r.Intn(4)], r.Intn(40))
}

func aGroup(r *rand.Rand) string { return []string{"North", "South", "East"}[r.Intn(3)] }

// right tells the first formula of the sheet whose result is not what its ranges hold.
func right(w *sheets.Workbook) string {
	used := w.Used("Sheet1")
	cells := map[[2]int]sheets.Cell{}
	for p, c := range w.Cells(used) {
		cells[[2]int{p.Row, p.Col}] = c
	}
	same := func(a, b sheets.Cell) bool {
		return a.Kind == b.Kind && a.Number == b.Number && strings.EqualFold(a.Text, b.Text)
	}
	for row := 2; row <= used.Row2; row++ {
		for col := 4; col <= 9; col++ {
			c := cells[[2]int{row, col}]
			if c.Formula == "" {
				continue
			}
			type area struct{ col, from, to int }
			var areas []area
			for _, m := range namedCells.FindAllStringSubmatch(c.Formula, -1) {
				a := area{col: int(m[1][0]-'A') + 1}
				a.from, _ = strconv.Atoi(m[2])
				if a.to, _ = strconv.Atoi(m[4]); a.to == 0 {
					a.to = a.from
				}
				areas = append(areas, a)
			}
			at := func(a area) sheets.Cell { return cells[[2]int{a.from, a.col}] }
			over := func(a area, fn func(i int, c sheets.Cell) bool) {
				for r := a.from; r <= a.to && fn(r-a.from, cells[[2]int{r, a.col}]); r++ {
				}
			}
			want, text := 0.0, ""
			switch name, _, _ := strings.Cut(strings.TrimPrefix(c.Formula, "="), "("); {
			case name == "IF":
				first := -1
				over(areas[1], func(i int, x sheets.Cell) bool {
					if same(x, at(areas[0])) {
						first = i + 1
					}
					return first < 0
				})
				if text = "Yes"; first == row-1 {
					text = "No"
				}
			case name == "COUNTIF" && strings.Contains(c.Formula, "<"):
				over(areas[0], func(_ int, x sheets.Cell) bool {
					if x.Kind == sheets.Number && x.Number < at(areas[1]).Number {
						want++
					}
					return true
				})
			case name == "COUNTIF":
				over(areas[0], func(_ int, x sheets.Cell) bool {
					if same(x, at(areas[1])) {
						want++
					}
					return true
				})
			case name == "SUM":
				over(areas[0], func(_ int, x sheets.Cell) bool { want += x.Number; return true })
			case name == "SUMIFS":
				over(areas[1], func(i int, x sheets.Cell) bool {
					if same(x, at(areas[2])) {
						want += cells[[2]int{areas[0].from + i, areas[0].col}].Number
					}
					return true
				})
			case name == "VLOOKUP":
				for r := areas[1].from; r <= areas[1].to; r++ {
					if same(cells[[2]int{r, 1}], at(areas[0])) {
						want = cells[[2]int{r, 3}].Number
						break
					}
				}
			}
			if c.Number != want || text != "" && c.Text != text || c.Unknown {
				return fmt.Sprintf("%s holds %s: %v, not %v%s", sheets.Place{Sheet: "Sheet1", Row: row, Col: col}, c.Formula, c, want, text)
			}
		}
	}
	return ""
}

var namedCells = regexp.MustCompile(`\$?([A-C])\$?(\d+)(?::\$?([A-C])\$?(\d+))?`)
