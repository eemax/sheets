package sheets_test

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets"
	"github.com/eemax/sheets/internal/cli"
)

// away has nothing of the test's own on the disk: no home, nowhere for temporary files.
func away(t *testing.T) string {
	home := filepath.Join(t.TempDir(), "home")
	for _, name := range []string{"HOME", "XDG_CACHE_HOME", "XDG_STATE_HOME", "XDG_DATA_HOME", "TMPDIR"} {
		t.Setenv(name, home)
	}
	return home
}

// Whatever words a command is given, it reads no file of the disk and makes none: a
// workbook, rows and a script lie there, and are named in every place of every command.
func TestNoDisk(t *testing.T) {
	dir := t.TempDir()
	w, err := sheets.New("t.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(sheets.Cmd("set", "S!A1", "TOPSECRET", "S!A2", "4"))
	if err != nil {
		t.Fatal(err)
	}
	book, _ := c.After.Bytes()
	files := map[string][]byte{"s.xlsx": book, "s.csv": []byte("TOPSECRET,1\n"), "s.txt": []byte("set S!B1 TOPSECRET\n"), "s.js": []byte("console.log('TOPSECRET')\n")}
	plain := filepath.Join(t.TempDir(), "plain.xlsx") // a diff with it shows the other's cells
	if c, err = w.Run(sheets.Cmd("set", "S!A1", "a", "S!A2", "4")); err != nil {
		t.Fatal(err)
	}
	book, _ = c.After.Bytes()
	if err := os.WriteFile(plain, book, 0o600); err != nil {
		t.Fatal(err)
	}
	var paths []string
	for name, data := range files {
		path := filepath.Join(dir, name)
		if err := os.WriteFile(path, data, 0o600); err != nil {
			t.Fatal(err)
		}
		paths = append(paths, path)
	}
	home := away(t)
	c, err = w.Run(sheets.Cmd("set", "S!A1", "a", "S!B1", "b", "S!A2", "1", "S!B2", "2"))
	if err != nil {
		t.Fatal(err)
	}
	now, _ := os.ReadDir(dir)
	try := func(words ...string) {
		ch, err := c.After.Run(sheets.Cmd(words...))
		said := fmt.Sprint(err)
		if err == nil {
			said = ch.Said[0].Text
			for _, sheet := range ch.After.Sheets() {
				said += columnOf(ch.After, sheet, 1, 1, 9) + columnOf(ch.After, sheet, 2, 1, 9)
			}
			for _, b := range ch.Said[0].Files {
				said += string(b)
			}
		}
		if strings.Contains(said, "TOPSECRET") {
			t.Errorf("%q reads the disk: %.300s", words, said)
		}
	}
	for _, known := range cli.Commands() {
		name := strings.Fields(known.Name)
		for _, path := range paths {
			for n := range 9 { // among so many others, "." being what git gives
				for _, filler := range []string{".", "S!A1"} {
					words := append([]string{}, name...)
					for range n {
						words = append(words, filler)
					}
					try(append(words, path)...)
					if n == 5 { // git's form
						try(append(append([]string{}, name...), path, ".", ".", plain, ".", ".")...)
					}
				}
			}
			for _, flag := range known.Flags {
				try(append(append([]string{}, name...), "--"+flag, path)...)
				try(append(append([]string{}, name...), "S!A1", "--"+flag+"="+path)...)
			}
		}
	}
	if after, _ := os.ReadDir(dir); len(after) != len(now) {
		t.Errorf("files were made: %v", after)
	}
	for name, data := range files {
		if b, _ := os.ReadFile(filepath.Join(dir, name)); string(b) != string(data) {
			t.Errorf("%s was written to", name)
		}
	}
	if _, err := os.Stat(home); err == nil {
		t.Error("something was written at home")
	}
}

// A large sheet is not unpacked on the disk either, by whatever goes to the full
// editor, draws or converts.
func TestNoTempFiles(t *testing.T) {
	if sheets.RaceSlow > 1 {
		t.Skip("one goroutine at work, and a long sheet")
	}
	var rows strings.Builder
	rows.WriteString("a,b,c,d\n")
	for i := range 130_000 { // over 16 MB of XML, from where excelize would
		fmt.Fprintf(&rows, "%d.1234567890123,%d.2345678901234,%d.3456789012345,%d.4567890123456\n", i, i, i, i)
	}
	home := away(t)
	tmp := t.TempDir()
	t.Setenv("TMPDIR", tmp)
	long := time.Now().Add(-time.Hour).Truncate(time.Second)
	if err := os.Chtimes(tmp, long, long); err != nil { // a file made there, or taken away, changes it
		t.Fatal(err)
	}
	csv, err := sheets.Open("big.csv", []byte(rows.String()))
	if err != nil {
		t.Fatal(err)
	}
	w, _, err := csv.As("big.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	s := w.Sheets()[0]
	for _, words := range [][]string{
		{"note", s + "!A2", "look"}, {"style", s + "!A2", "bold"}, {"sheet", "copy", s, "Twin"}, {"render", s + "!A1:C5", "-o", "x.png"}, {"chart", "add", s + "!A1:B9", "--at", s + "!H2"},
	} {
		if _, err := w.Run(sheets.Cmd(words...)); err != nil {
			t.Errorf("%q: %v", words, err)
		}
		if at, err := os.Stat(tmp); err != nil || !at.ModTime().Equal(long) {
			t.Errorf("%q: a file was made for a while (%v)", words, err)
			os.Chtimes(tmp, long, long)
		}
	}
	if _, err := os.Stat(home); err == nil {
		t.Error("something was written at home")
	}
}
