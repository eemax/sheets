package sheets

import (
	"encoding/json"
	"fmt"
	"math/rand"
	"slices"
	"strings"
	"testing"
)

// A CSV file is edited by an editor of its own. Held, it says as much of its
// changes as a workbook of the same cells does: where the cells went, and which
// changed. Most of its values are found once, so the way is also held to the
// cells themselves.
func TestCSVSaysWhatABookDoes(t *testing.T) {
	seen := map[string]int{}
	seeds, least := int64(60), 50
	if raceSlow > 1 {
		seeds, least = 8, 5
	}
	for seed := range seeds {
		r := rand.New(rand.NewSource(seed))
		var text strings.Builder
		text.WriteString("Name,Of,Cost\n")
		for i := range 12 {
			fmt.Fprintf(&text, "n%d,o%d,%d\n", 1000+r.Intn(90)*100+i, i, 1000+r.Intn(90)*100+i)
		}
		csv, err := Open("Costs.csv", []byte(text.String()))
		if err != nil {
			t.Fatal(err)
		}
		book, _, err := csv.As("Costs.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		next := 100000
		for range 5 {
			var cmds []Command // now and then two are one change
			for range 1 + r.Intn(2) {
				next++
				row := 2 + r.Intn(8)
				words := [][]string{
					{"rows", "insert", fmt.Sprint(row), "-n", "2"},
					{"rows", "delete", fmt.Sprint(row)},
					{"cols", "insert", "B"},
					{"cols", "delete", "B"},
					{"sort", "A2:C9", "A:desc"},
					{"sort", "A2:B11", "B"},
					{"set", fmt.Sprintf("C%d", row), fmt.Sprint(next)},
					{"set", fmt.Sprintf("E%d", row), "=1+1"}, // by the full editor
					{"clear", fmt.Sprintf("A%d:B%d", row, row+1)},
				}[r.Intn(9)]
				cmds = append(cmds, Cmd(words...))
			}
			of, errOf := csv.Run(cmds...)
			as, errAs := book.Run(cmds...)
			if errOf != nil || errAs != nil {
				if (errOf == nil) != (errAs == nil) {
					t.Fatalf("seed %d, %v: the CSV file says %v, the workbook %v", seed, cmds, errOf, errAs)
				}
				continue
			}
			got, _ := json.Marshal(of.Way)
			want, _ := json.Marshal(as.Way)
			if string(got) != string(want) {
				t.Fatalf("seed %d, %v:\nthe CSV file's cells went %s\nthe workbook's           %s", seed, cmds, got, want)
			}
			if a, b := changesOf(of), changesOf(as); !slices.Equal(a, b) {
				t.Fatalf("seed %d, %v:\nthe CSV file changed %v\nthe workbook         %v", seed, cmds, a, b)
			}
			wrote := map[Place]bool{}
			for _, c := range of.Cells() {
				wrote[c.Place] = c.Written
			}
			for p, c := range csv.Cells(csv.Used("Costs")) {
				if q, ok := of.Way.To(p); ok && !wrote[q] && of.After.Cell(q).Shown() != c.Shown() {
					t.Fatalf("seed %d, %v: %s held %s and is led to %s, which holds %s", seed, cmds, p, c.Shown(), q, of.After.Cell(q).Shown())
				}
			}
			if of.Way.Moves() {
				seen["moved"]++
			}
			seen["changes"]++
			csv, book = of.After, as.After
		}
	}
	if seen["moved"] < least {
		t.Errorf("too little was tried: %v", seen)
	}
}

func changesOf(c *Change) (out []string) {
	for _, x := range c.Cells() {
		out = append(out, fmt.Sprint(x.Place, x.Was, x.Before.Shown(), x.After.Shown(), x.Written))
	}
	slices.Sort(out)
	return out
}
