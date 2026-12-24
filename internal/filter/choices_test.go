package filter

import (
	"math/rand/v2"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// The word of each line of a list, put in a condition, lets that line's cells
// through and no others; so do several together.
func TestChoicesAsConditions(t *testing.T) {
	rnd := rand.New(rand.NewPCG(5, 6))
	words := []string{"Open", "OPEN", " open ", "co-op", "coop", "Straße", "STRASSE", "År", "år", "x\u00a02", "x 2", "x²", "TRUE", "5", "5.0", "12%", "blank", "March", "mar", "Q1", "", " ", "2026-03-05", "2026", "5.00", "#N/A", "a*b", `say "x"`, `"5"`, "a, b", "1,000", "two\nlines", "\u00a0", "=5", "<> 5", "A and B", "in x", "46086", "–", "'", "not blank"}
	asked, unsaid := 0, 0
	for range 6_000 {
		var cells []Cell
		for range 1 + rnd.IntN(10) {
			switch rnd.IntN(5) {
			case 0:
				n := []float64{5, 5.004, 0.12, 0, 1000, 5 + 1e-15, 46086, 2026}[rnd.IntN(8)]
				cells = append(cells, Cell{Kind: grid.Number, Num: n, Shown: []string{grid.ShowNumber(n), strconv.FormatFloat(n, 'f', 2, 64), "1,000", ""}[rnd.IntN(4)]})
			case 1:
				when := time.Date(2026+rnd.IntN(2), time.Month(3+rnd.IntN(2)), 5+rnd.IntN(2), rnd.IntN(2), 0, 0, 0, time.UTC)
				cells = append(cells, Cell{Kind: grid.Number, Num: float64(when.Unix())/86400 + 25569, Shown: when.Format([]string{"2006-01-02", "January", "2006", "Jan 2"}[rnd.IntN(4)]), Dated: true, When: when})
			case 2:
				cells = append(cells, Cell{Kind: grid.Bool, Shown: "TRUE"})
			default:
				w := words[rnd.IntN(len(words))]
				cells = append(cells, Cell{Kind: grid.Text, Text: w, Shown: w})
			}
		}
		list := Choices(cells, nil, false)
		rows, total, some, want := 0, 0, []string{}, 0
		for _, c := range list {
			total += c.Rows
			if c.Word == "" {
				unsaid++
				continue
			}
			got := passes(t, "in "+c.Word, cells)
			if got != c.Rows {
				t.Fatalf("%q is said to have %d cells, and in %s lets %d through, of %+v", c.Shown, c.Rows, c.Word, got, cells)
			}
			asked++
			if rnd.IntN(2) == 0 {
				some, want = append(some, c.Word), want+c.Rows
			}
			rows++
		}
		if total != len(cells) {
			t.Fatalf("the list has %d cells of %+v: %+v", total, cells, list)
		}
		if len(some) > 0 {
			if got := passes(t, "in "+strings.Join(some, ", "), cells); got != want {
				t.Fatalf("in %s lets %d through, not %d, of %+v", strings.Join(some, ", "), got, want, cells)
			}
		}
	}
	if asked < 10_000 || unsaid > asked/5 {
		t.Errorf("%d lines asked for, %d have no word", asked, unsaid)
	}
}

func passes(t *testing.T, cond string, cells []Cell) (n int) {
	c, _, err := Build(0, cond, cells, false)
	if err != nil {
		t.Fatalf("%s: %v, over %+v", cond, err, cells)
	}
	in, err := c.Shows(cells)
	if err != nil {
		t.Fatal(err)
	}
	for _, yes := range in {
		if yes {
			n++
		}
	}
	return n
}

// Under other columns' choices the list has what shows alone.
func TestChoicesOfSome(t *testing.T) {
	cells := texts("Open", "Held", "open", "")
	list := Choices(cells, []bool{true, false, true, false}, false)
	if len(list) != 1 || list[0].Shown != "Open" || list[0].Rows != 2 || !slices.Equal([]string{list[0].Word}, []string{"Open"}) {
		t.Errorf("%+v", list)
	}
}
