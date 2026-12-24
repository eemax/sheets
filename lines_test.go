package sheets

import (
	"archive/zip"
	"bytes"
	"maps"
	"math/rand"
	"os"
	"slices"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/xlsxtest"
)

// The commands of one Run, and the lines of a `do`, leave the workbook and say
// what they do one by one, each on the file the other left.
func TestLinesAsOne(t *testing.T) {
	var ran atomic.Int64
	eachBook(t, func(t *testing.T, i int, file string) {
		start := opened(t, file)
		if start == nil {
			return
		}
		r := rand.New(rand.NewSource(int64(7000 + i)))
		rounds := 3
		if raceSlow > 1 {
			rounds = 1
		}
		for range rounds {
			w := start
			var cmds []Command
			var said, lines []string
			files := map[string][]byte{}
			fixed := false
			for range 6 {
				cmd := anEdit(r, w)
				c, err := w.Run(cmd)
				if err != nil || c.After.state == w.state {
					continue // a refusal, which would stop them all
				}
				cmds = append(cmds, cmd)
				maps.Copy(files, cmd.Files)
				said, lines = append(said, c.Said[0].Text), append(lines, cmd.String())
				data, err := c.After.Bytes()
				if err != nil {
					t.Fatal(err)
				}
				// An error Excel stores in a form of its own gets that when a run
				// ends, and the next one writes what was added for it its own way.
				fixed = fixed || bytes.Contains(data, []byte("rdrichvaluestructure"))
				if w, err = Open(w.Name(), append([]byte(nil), data...)); err != nil {
					t.Fatal(err)
				}
			}
			if len(cmds) < 2 || fixed {
				continue
			}
			alone := func() []byte {
				w := start
				for _, cmd := range cmds {
					c, err := w.Run(cmd)
					if err != nil {
						t.Fatal(err)
					}
					data, err := c.After.Bytes()
					if err != nil {
						t.Fatal(err)
					}
					if w, err = Open(w.Name(), append([]byte(nil), data...)); err != nil {
						t.Fatal(err)
					}
				}
				data, err := w.Bytes()
				if err != nil {
					t.Fatal(err)
				}
				return inOrder(t, data)
			}
			want := alone()
			script := strings.Join(lines, "\n")
			same := func(what string, run func() (*Change, error)) *Change {
				var c *Change
				// The full editor numbers new parts in no fixed order (see TestEdits):
				// both are made anew until they had the same.
				var differs error
				for try := range 12 {
					if try > 0 {
						want = alone()
					}
					var err error
					if c, err = run(); err != nil {
						t.Fatalf("%s of\n%s\n%v", what, script, err)
					}
					data, err := c.After.Bytes()
					if err != nil {
						t.Fatal(err)
					}
					if differs = xlsxtest.SameSpelledOut(inOrder(t, data), want); differs == nil {
						break
					}
				}
				if differs != nil {
					t.Fatalf("%s of\n%s\nis not its lines one by one: %v", what, script, differs)
				}
				return c
			}
			c := same("a run", func() (*Change, error) { return start.Run(cmds...) })
			for k, s := range c.Said {
				if s.Text != said[k] {
					t.Fatalf("%s\nline %d says\n%s\nalone\n%s", script, k+1, s.Text, said[k])
				}
			}
			same("a do", func() (*Change, error) { return start.Run(Command{Words: []string{"do"}, Input: script, Files: files}) })
			ran.Add(1)
		}
	})
	if t.Logf("%d runs", ran.Load()); raceSlow == 1 && !testing.Short() && ran.Load() < 50 {
		t.Error("too few to tell")
	}
}

// inOrder is a file with its parts by name: the full editor writes those it
// passes on in no fixed order.
func inOrder(t *testing.T, data []byte) []byte {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	slices.SortFunc(zr.File, func(a, b *zip.File) int { return strings.Compare(a.Name, b.Name) })
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		if f.Method == zip.Store && f.UncompressedSize64 > 0 {
			t.Errorf("%s is not deflated", f.Name)
		}
		if f.Comment != "" {
			t.Errorf("%s has a comment: %s", f.Name, f.Comment)
		}
		if err := zw.Copy(f); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// Sorting rows that stand in order already reaches no formula, whatever is known
// of the workbook.
func TestSortedAlready(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/reach.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	var said []string
	for _, ready := range []bool{false, true} {
		w, err := Open("reach.xlsx", data)
		if err != nil {
			t.Fatal(err)
		}
		c, err := w.Run(Cmd("move", "D!D2:D5", "D!B1"), Cmd("set", "S!E10", "3088"), Cmd("move", "S!C2:D4", "S!D11"))
		if err != nil {
			t.Fatal(err)
		}
		b, err := c.After.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		if w, err = Open("reach.xlsx", append([]byte(nil), b...)); err != nil {
			t.Fatal(err)
		}
		if ready {
			w.Ready()
		}
		if c, err = w.Run(Cmd("sort", "D!A7:B7", "B:desc")); err != nil {
			t.Fatal(err)
		}
		said = append(said, c.Said[0].Text)
	}
	if said[0] != said[1] || strings.Contains(said[0], "warning") {
		t.Errorf("it says\n%s\nand of a workbook ready to be typed into\n%s", said[0], said[1])
	}
}
