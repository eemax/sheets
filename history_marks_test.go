package sheets

import (
	"encoding/json"
	"math/rand"
	"strings"
	"sync/atomic"
	"testing"
)

// The mark of a version is worked out from the one marked before it, and says the same as
// one worked out from its file alone, whatever changes came between; and two versions
// have the same only where their cells are the same.
func TestMarksOfVersions(t *testing.T) {
	var marked, others atomic.Int64
	eachBook(t, func(t *testing.T, i int, file string) {
		w := opened(t, file)
		if w == nil {
			return
		}
		r := rand.New(rand.NewSource(int64(400 + i)))
		w.markOf()
		for range 5 {
			cmd := anEdit(r, w)
			c, err := w.Run(cmd)
			if err != nil {
				continue
			}
			same := w.markByCells() == c.After.markByCells()
			was, now := w.markOf(), c.After.markOf()
			if (was == now) != same {
				t.Errorf("%s: by rows the mark stays is %v, by cells %v", cmd, was == now, same)
			}
			data, err := c.After.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			anew, err := Open(w.Name(), data)
			if err != nil {
				t.Fatal(err)
			}
			if got := anew.markOf(); got != now {
				t.Errorf("%s: of its file the mark is %s, was %s", cmd, got, now)
			}
			if marked.Add(1); !same {
				others.Add(1)
			}
			w = c.After
		}
	})
	if t.Logf("%d versions, %d with other cells", marked.Load(), others.Load()); raceSlow == 1 && !testing.Short() && others.Load() < 100 {
		t.Error("too few to tell")
	}
}

// Histories are kept by programs: one written down with the marks of before is read, and
// a change that comes to something else is still seen by them.
func TestHistoryWithMarksOfBefore(t *testing.T) {
	h := NewHistory(costs(t))
	for _, line := range []string{"set Costs!B4 20", "sort Costs Price", "set Costs!C4 1"} {
		h = then(t, h, line)
	}
	data, err := json.Marshal(h)
	if err != nil {
		t.Fatal(err)
	}
	old, n := string(data), 0
	versions := []*Workbook{costs(t)}
	for _, c := range h.Changes() {
		versions = append(versions, c.After)
	}
	for _, w := range versions {
		n += strings.Count(old, `"`+w.markOf()+`"`)
		old = strings.ReplaceAll(old, `"`+w.markOf()+`"`, `"`+w.markByCells()+`"`)
	}
	if n < 3 || strings.Contains(old, markedByRows) {
		t.Fatalf("%d marks found in %s", n, old)
	}
	got, err := OpenHistory(costs(t), []byte(old))
	if err != nil || len(got.Changes()) != 3 || sameCells(got.Now(), h.Now()) != nil {
		t.Fatalf("%v", err)
	}
	if _, err := OpenHistory(costs(t), []byte(strings.Replace(old, `"20"`, `"21"`, 1))); err == nil {
		t.Error("another number is taken for the one there was")
	}
}
