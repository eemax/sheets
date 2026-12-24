package cli

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"html"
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
	var gone map[string]bool // the kinds of rules a person made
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
			after := rules(styled)
			var recorded []string // the rules that are, each over the cells its record names
			for _, r := range now {
				if on, rule, _ := strings.Cut(r, ": "); !gone[ruleKind(rule)] {
					recorded = append(recorded, on+": "+ruleKind(rule))
					if !slices.Contains(after, r) {
						t.Fatalf("%s, seed %d, %s: %q, and fmt takes off %s\n%s", from, seed, editor, done, r, names(t, data))
					}
				}
			}
			slices.Sort(recorded)
			if recs := recordsIn(t, data); !slices.Equal(recs, recorded) {
				t.Fatalf("%s, seed %d, %s: %q leaves the rules\n%s\nand the records\n%s\n%s", from, seed, editor, done, strings.Join(recorded, "\n"), strings.Join(recs, "\n"), said[editor])
			}
			if len(gone) == 0 && !slices.Equal(after, now) {
				t.Fatalf("%s, seed %d, %s: %q leaves\n%s\nand fmt\n%s\nnames\n%s\n%s", from, seed, editor, done, strings.Join(now, "\n"), strings.Join(after, "\n"), names(t, data), said[editor])
			}
		}
	}
	alone := false       // one record left over the same cells, beside rules of a person's
	if rng.Intn(3) > 0 { // a rule that reads the row above: at the top it moves the plain way
		do("cond", "BOOK", "a!B2:B5", "=$B2<>$B1", "bold")
		alone = rng.Intn(3) == 0
		if !alone {
			do("cond", "BOOK", "a!A2:D9", "=$B2>=$C3", "italic") // parts where the table's cells move
			do("cond", "BOOK", "a!A2:D9", "top 3", "bold")
		}
		drop := rng.Int63()
		for _, p := range books {
			oneElement(t, p)
			gone = forget(t, p, alone, rand.New(rand.NewSource(drop)))
		}
	}
	table := alone || rng.Intn(3) > 0
	if table {
		do("table", "add", "BOOK", "a!A1:B5", "--name", "Tab")
	}
	if alone { // its element moves the plain way, and the record with it
		do("rows", "insert", "BOOK", "a!2")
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

// The attributes stand in whatever order the editor writes them.
var (
	aRecord  = regexp.MustCompile(`<definedName [^<]*comment="cond [^<]*</definedName>`)
	recordOn = regexp.MustCompile(`>([^<>]*)</definedName>`)
	recordIs = regexp.MustCompile(`comment="cond ([^"]*)"`)
)

// recordSays is which kind of rule a record is of, and over which cells.
func recordSays(m string) (kind, on string) {
	return ruleKind(recordIs.FindStringSubmatch(m)[1]), recordOn.FindStringSubmatch(m)[1]
}

var ruleRef = regexp.MustCompile(`\$?[A-Z]{1,3}\$?[0-9]+|#REF!`)

// ruleKind is a rule without the cells it reads and the colour of its bars, as a list
// or a record says it.
func ruleKind(rule string) string {
	rule = ruleRef.ReplaceAllString(html.UnescapeString(rule), "@")
	if q := strings.Split(rule, "'"); len(q) == 3 { // '> 400' fill=lightgreen
		return q[1]
	}
	if word, _, _ := strings.Cut(rule, " "); slices.Contains([]string{"bars", "scale", "icons"}, word) {
		return word
	}
	return rule
}

// recordsIn are a workbook's records of rules: over which cells, and of what kind.
func recordsIn(t *testing.T, data []byte) (out []string) {
	for _, m := range aRecord.FindAllString(names(t, data), -1) {
		kind, on := recordSays(m)
		if strings.Contains(on, "#REF!") {
			continue // its cells went, and its rule: read by nobody
		}
		out = append(out, strings.NewReplacer("$", "", "a!", "", ",", " ").Replace(on)+": "+kind)
	}
	slices.Sort(out)
	return out
}

// forget takes the records of some kinds of rules off, as if a person had made them,
// and gives the kinds: of the rules over the same cells one keeps its record at least,
// and no more if alone.
func forget(t *testing.T, book string, alone bool, rng *rand.Rand) map[string]bool {
	t.Helper()
	gone := map[string]bool{}
	eachPart(t, book, func(name string, b []byte) []byte {
		if name != "xl/workbook.xml" {
			return b
		}
		var kinds []string
		over := map[string][]string{}
		for _, m := range aRecord.FindAllString(string(b), -1) {
			k, on := recordSays(m)
			if !slices.Contains(kinds, k) {
				kinds = append(kinds, k)
			}
			over[on] = append(over[on], k)
		}
		slices.Sort(kinds) // the same of both books
		for _, i := range rng.Perm(len(kinds)) {
			if !alone && rng.Intn(3) > 0 {
				continue
			}
			gone[kinds[i]] = true
			for _, ks := range over {
				if !slices.ContainsFunc(ks, func(k string) bool { return !gone[k] }) {
					delete(gone, kinds[i]) // the last there
				}
			}
		}
		return aRecord.ReplaceAllFunc(b, func(m []byte) []byte {
			if k, _ := recordSays(string(m)); gone[k] {
				return nil
			}
			return m
		})
	})
	return gone
}

// oneElement puts the rules over the same cells into one element, as Excel saves them.
func oneElement(t *testing.T, book string) {
	t.Helper()
	el := regexp.MustCompile(`(?s)<conditionalFormatting sqref="([^"]*)">(.*?)</conditionalFormatting>`)
	eachPart(t, book, func(name string, b []byte) []byte {
		if !strings.HasPrefix(name, "xl/worksheets/sheet") {
			return b
		}
		by := map[string]string{}
		for _, m := range el.FindAllSubmatch(b, -1) {
			by[string(m[1])] += string(m[2])
		}
		return el.ReplaceAllFunc(b, func(m []byte) []byte {
			sq := string(el.FindSubmatch(m)[1])
			rules := by[sq]
			if rules == "" {
				return nil
			}
			delete(by, sq)
			return []byte(`<conditionalFormatting sqref="` + sq + `">` + rules + `</conditionalFormatting>`)
		})
	})
}

// eachPart writes a workbook again with what fn makes of each of its parts.
func eachPart(t *testing.T, book string, fn func(name string, b []byte) []byte) {
	t.Helper()
	data, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, _ := io.ReadAll(r)
		w, err := zw.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(fn(f.Name, b)); err != nil {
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
