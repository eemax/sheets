package cli

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"math/rand"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"
)

// Excel saves the rules over the same cells in one element. Whatever edit moves,
// parts or cuts them, each keeps its record: fmt after it takes none off, and both
// editors leave the same rules. SEED=n for others, ROUNDS=n for more.
func TestRecordsGoWithTheirRules(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	number := func(name string, or int) int {
		if n, err := strconv.Atoi(os.Getenv(name)); err == nil {
			return n
		}
		return or
	}
	few := 10
	if raceSlow > 1 { // wrong answers are the plain run's to find: a round is 30 s here
		few = 1
	}
	seed, rounds := number("SEED", 1), number("ROUNDS", few)
	for i := range rounds {
		for _, book := range []string{"excel_r1.xlsx", "excel_r2.xlsx", "excel_r3.xlsx"} {
			recordsRound(t, book, int64(seed*1000+i))
		}
	}
}

func recordsRound(t *testing.T, from string, seed int64) {
	t.Helper()
	rng := rand.New(rand.NewSource(seed))
	b, err := os.ReadFile(filepath.Join("../xlsx/testdata/rules", from))
	if err != nil {
		t.Fatal(err)
	}
	dir := t.TempDir()
	books := map[string]string{"always": filepath.Join(dir, "always.xlsx"), "never": filepath.Join(dir, "never.xlsx")}
	run := func(args ...string) (string, int) {
		var out bytes.Buffer
		code := Main(args, strings.NewReader(""), &out, &out)
		return out.String(), code
	}
	rules := func(book string) (out []string) {
		text, _ := run("cond", book, "a", "--list", "--json")
		var got struct {
			Formats []struct {
				Range, Rule string
				Banding     bool
			}
		}
		if err := json.Unmarshal([]byte(text), &got); err != nil && !strings.HasPrefix(text, "[") {
			t.Fatalf("%v: %s", err, text)
		} else if err != nil {
			if err := json.Unmarshal([]byte(text), &got.Formats); err != nil {
				t.Fatal(err)
			}
		}
		for _, f := range got.Formats {
			if !f.Banding {
				out = append(out, f.Range+": "+f.Rule)
			}
		}
		slices.Sort(out)
		return out
	}
	for _, p := range books {
		if err := os.WriteFile(p, b, 0o644); err != nil {
			t.Fatal(err)
		}
	}
	var done []string
	do := func(args ...string) {
		done = append(done, strings.Join(args, " "))
		said := map[string]string{}
		codes := map[string]int{}
		for editor, p := range books {
			t.Setenv("SHEETS_STREAM", editor)
			with := slices.Clone(args)
			with[slices.Index(with, "BOOK")] = p
			said[editor], codes[editor] = run(with...)
		}
		if strings.Contains(said["always"], "unknown flag") || strings.Contains(said["always"], "unknown command") {
			t.Fatal(said["always"])
		}
		if codes["always"] != codes["never"] {
			t.Fatalf("%s, seed %d: %q: %s / %s", from, seed, done, said["always"], said["never"])
		}
		var were []string
		for _, editor := range []string{"always", "never"} {
			now := rules(books[editor])
			if len(now) == 0 {
				t.Fatalf("%s, seed %d: %q leaves no rule", from, seed, done)
			}
			if were != nil && !slices.Equal(were, now) {
				t.Fatalf("%s, seed %d: %q: the streaming editor leaves\n%s\nthe full one\n%s", from, seed, done, strings.Join(were, "\n"), strings.Join(now, "\n"))
			}
			were = now
			styled := filepath.Join(dir, "styled.xlsx")
			data, err := os.ReadFile(books[editor])
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(styled, data, 0o644); err != nil {
				t.Fatal(err)
			}
			if out, code := run("fmt", styled); code != 0 {
				t.Fatalf("%s, seed %d: fmt after %q: %s", from, seed, done, out)
			}
			if after := rules(styled); !slices.Equal(after, now) {
				t.Fatalf("%s, seed %d, %s: %q leaves\n%s\nand fmt\n%s\nnames\n%s\n%s", from, seed, editor, done, strings.Join(now, "\n"), strings.Join(after, "\n"), names(t, data), said[editor])
			}
		}
	}
	if rng.Intn(3) > 0 { // a rule that reads the row above: at the top it moves the plain way
		do("cond", "BOOK", "a!B2:B5", "=$B2<>$B1", "bold")
		do("cond", "BOOK", "a!A2:D9", "=$B2>$C3", "italic") // parts where the table's cells move
		do("cond", "BOOK", "a!A2:D9", "top 3", "bold")
		for _, p := range books {
			oneElement(t, p)
		}
	}
	table := rng.Intn(3) > 0
	if table {
		do("table", "add", "BOOK", "a!A1:B5", "--name", "Tab")
	}
	for range 4 {
		row := 2 + rng.Intn(4)
		switch rng.Intn(8) {
		case 0, 1:
			do("rows", "insert", "BOOK", fmt.Sprintf("a!%d", row))
		case 2:
			do("rows", "delete", "BOOK", fmt.Sprintf("a!%d", row))
		case 3:
			do("cols", "insert", "BOOK", "a!"+[]string{"A", "C"}[rng.Intn(2)])
		case 4:
			if table {
				do("table", "total", "BOOK", "Tab", "Utfall=sum")
				do("table", "total", "BOOK", "Tab", "--off")
			}
		case 5:
			do("cond", "BOOK", fmt.Sprintf("a!B%d", row), "--clear")
		case 6:
			do("copy", "BOOK", fmt.Sprintf("a!B%d:B%d", row, row+1), "a!H12")
		case 7:
			do("move", "BOOK", fmt.Sprintf("a!C%d:C%d", row, row+1), "a!K9")
		}
	}
}

// names are a workbook's records, for a failure.
func names(t *testing.T, data []byte) string {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	r, err := zr.Open("xl/workbook.xml")
	if err != nil {
		t.Fatal(err)
	}
	b, _ := io.ReadAll(r)
	return strings.Join(regexp.MustCompile(`<definedName.*?</definedName>`).FindAllString(string(b), -1), "\n")
}

// oneElement puts the rules over the same cells into one element, as Excel saves them.
func oneElement(t *testing.T, book string) {
	t.Helper()
	data, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	el := regexp.MustCompile(`(?s)<conditionalFormatting sqref="([^"]*)">(.*?)</conditionalFormatting>`)
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, _ := io.ReadAll(r)
		if strings.HasPrefix(f.Name, "xl/worksheets/sheet") {
			by := map[string]string{}
			for _, m := range el.FindAllSubmatch(b, -1) {
				by[string(m[1])] += string(m[2])
			}
			b = el.ReplaceAllFunc(b, func(m []byte) []byte {
				sq := string(el.FindSubmatch(m)[1])
				rules := by[sq]
				if rules == "" {
					return nil
				}
				delete(by, sq)
				return []byte(`<conditionalFormatting sqref="` + sq + `">` + rules + `</conditionalFormatting>`)
			})
		}
		w, err := zw.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(b); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(book, out.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
}
