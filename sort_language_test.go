package sheets

import (
	"fmt"
	"math/rand"
	"slices"
	"strings"
	"testing"
)

// As a program calls it: the rows a filter shows, and all of them, in the order of the
// language its person has; the same as the command gives, by both editors.
func TestOrderInLanguage(t *testing.T) {
	w := asks(t, "t.xlsx", "Name\tUnits\nÖrjan\t4\nZed\t5\nÅsa\t6\nWilma\t1\nAdam\t7\nVera\t8\n")
	f, err := w.Filter("S!A1:B7", Condition{Words: "Units > 3"})
	if err != nil {
		t.Fatal(err)
	}
	for _, x := range []struct{ lang, key, want string }{
		{"sv", "Name", "[6 7 3 4 2]"}, {"sv-SE", "Name:desc", "[2 4 3 7 6]"}, {"", "Name", "[6 4 2 7 3]"}, {"en", "Name", "[6 4 2 7 3]"}, {"da", "Name", "[6 7 3 2 4]"}, {"nb", "Name", "[6 7 3 2 4]"},
	} { // one after the other: what is kept of one language is not another's
		if got, err := f.OrderIn(x.lang, x.key); err != nil || fmt.Sprint(got) != x.want {
			t.Errorf("%s by %q: %v, %v", x.key, x.lang, got, err)
		}
	}
	if got, err := w.OrderIn("sv", "S", "Name"); err != nil || fmt.Sprint(got) != "[6 7 5 3 4 2]" {
		t.Errorf("all rows: %v, %v", got, err)
	}
	if list, err := w.ChoicesIn("sv", "S", "Name"); err != nil || list[0].Shown != "Adam" || list[5].Shown != "Örjan" {
		t.Errorf("the choices: %v, %v", list, err)
	}
	for _, lang := range []string{"de", "svenska"} {
		if _, err := f.OrderIn(lang, "Name"); err == nil || !strings.Contains(err.Error(), "sv (Swedish)") {
			t.Errorf("%s: %v", lang, err)
		}
	}
	for _, lang := range Languages() {
		if _, err := f.OrderIn(lang, "Name"); err != nil {
			t.Error(err)
		}
	}

	// The command goes the same way, and made again on another version it keeps the language.
	c, err := w.Run(Cmd("sort", "S", "Name", "--language", "sv"))
	if err != nil {
		t.Fatal(err)
	}
	names := func(w *Workbook) (out []string) {
		for row := 2; row <= w.Used("S").Row2; row++ {
			out = append(out, w.Cell(Place{"S", row, 1}).Shown())
		}
		return out
	}
	if got := strings.Join(names(c.After), " "); got != "Adam Vera Wilma Zed Åsa Örjan" {
		t.Errorf("sorted %s", got)
	}
	more, err := w.Run(Cmd("set", "S!A4", "Ärla"))
	if err != nil {
		t.Fatal(err)
	}
	again, err := c.Again(more.After, more.Way)
	if err != nil {
		t.Fatal(err)
	}
	if got := strings.Join(names(again.After), " "); got != "Adam Vera Wilma Zed Ärla Örjan" {
		t.Errorf("made again %s", got)
	}
}

// Whatever the words and the language, a sort moves rows and neither makes nor loses one.
func TestOrderInIsAPermutation(t *testing.T) {
	r := rand.New(rand.NewSource(7))
	letters := []rune("aAåÅäæøöÖüéwvzaa -'1ßþ²\u030a")
	for range 60 {
		rows := 2 + r.Intn(40)
		text := "Name\tN\n"
		for i := range rows {
			word := make([]rune, r.Intn(5))
			for j := range word {
				word[j] = letters[r.Intn(len(letters))]
			}
			text += fmt.Sprintf("x%s\t%d\n", string(word), i)
		}
		w := asks(t, "t.xlsx", text)
		for _, lang := range append(Languages(), "") {
			got, err := w.OrderIn(lang, "S!A1:B"+fmt.Sprint(rows+1), "Name", "N:desc")
			if err != nil {
				t.Fatal(err)
			}
			if len(got) != rows {
				t.Fatalf("%s: %d of %d rows", lang, len(got), rows)
			}
			slices.Sort(got)
			for i, row := range got {
				if row != i+2 {
					t.Fatalf("%s: %v of %d rows", lang, got, rows)
				}
			}
		}
	}
}
