package input

import (
	"encoding/csv"
	"math/rand"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/testwork"
)

func TestFields(t *testing.T) {
	for in, want := range map[string][][]string{
		"1,\"Blue\" chair,5\n2,plain,6\n": {{"1", "Blue chair", "5"}, {"2", "plain", "6"}},
		"\"a\" \"b\",c\n":                 {{`a "b"`, "c"}},
		"\"a \"\"b\"\"\",\"\",\"\"\"\"\n": {{`a "b"`, "", `"`}},
		"5\" pipe,\"x\ny\"\n":             {{`5" pipe`, "x\ny"}},
		"X,Y\r1,ok\r2,bye\r":              {{"X", "Y"}, {"1", "ok"}, {"2", "bye"}},
		"X,\"a\rb\"\r1,\"c\nd\"":          {{"X", "a\rb"}, {"1", "c\nd"}},
		"a\r\r\nb\n":                      {{"a"}, {""}, {"b"}},
		"a,b\r\n\r\n1,\"x\r\ny\"\r\n\r\n": {{"a", "b"}, {""}, {"1", "x\ny"}},
		"a,\n,\n":                         {{"a", ""}, {"", ""}},
	} {
		got, open := Fields{Sep: ","}.Rows(in)
		if !reflect.DeepEqual(got, want) || open != 0 {
			t.Errorf("%q is %q (open %d), not %q", in, got, open, want)
		}
	}
	for in, line := range map[string]int{"\"": 1, "X,Y\n1,\"hi\n2,bye\n": 2, "a\r\n\"x\r\ny\",\"z": 3, "a\rb\r\"c\r": 3, "\"a\"\"\n": 1} {
		if _, open := (Fields{Sep: ","}).Rows(in); open != line {
			t.Errorf("%q: the quote is on line %d, not %d", in, open, line)
		}
	}
}

// Text that is well formed is read as encoding/csv reads it, and what stands in the text makes
// up the whole of it.
func TestFieldsAsCSV(t *testing.T) {
	t.Parallel()
	pieces := []string{"a", "1,5", `"`, `""`, " ", "\n", "x;y", "é", ""}
	rnd := rand.New(rand.NewSource(3))
	for range testwork.Size(50000, 5000) {
		var rows [][]string
		for range 1 + rnd.Intn(4) {
			row := make([]string, 2+rnd.Intn(3))
			for i := range row {
				for range rnd.Intn(3) {
					row[i] += pieces[rnd.Intn(len(pieces))]
				}
			}
			rows = append(rows, row)
		}
		var b strings.Builder
		w := csv.NewWriter(&b)
		w.UseCRLF = rnd.Intn(2) == 0
		w.WriteAll(rows)
		if got, open := (Fields{Sep: ","}).Rows(b.String()); open != 0 || !reflect.DeepEqual(got, rows) {
			t.Fatalf("%q is read as %q, not %q", b.String(), got, rows)
		}
		x, whole := Fields{Sep: ","}, ""
		for s := b.String(); s != ""; {
			var raws []string
			body, next, _ := x.Each(s, func(raw, _ string) bool { raws = append(raws, raw); return true })
			whole += strings.Join(raws, ",") + s[body:next]
			s = s[next:]
		}
		if whole != b.String() {
			t.Fatalf("%q comes back as %q", b.String(), whole)
		}
	}
}
