package excel

import (
	"io"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"
	"time"
)

func TestCompare(t *testing.T) {
	for _, c := range []struct {
		a, b Value
		want Match
	}{
		{Num(0.1 + 0.2), Num(0.3), Same},
		{Num(1), Num(1 + 5e-13), Close},
		{Num(1), Num(1 + 1e-11), Differs},
		{Num(0), Num(1e-300), Differs},
		{Num(1), Str("1"), Differs},
		{Num(1), Boolean(true), Differs},
		{Str("a"), Str("A"), Differs},
		{Str("a "), Str("a"), Differs},
		{Err("#N/A"), Err("#N/A"), Same},
		{Err("#N/A"), Err("#REF!"), Differs},
		{Err("#N/A"), Str("#N/A"), Differs},
		{Value{}, Num(0), Differs},
	} {
		if got := Compare(c.a, c.b); got != c.want {
			t.Errorf("Compare(%s, %s) = %v, want %v", c.a, c.b, got, c.want)
		}
	}
	g := Grid{{Num(1)}, {Num(2)}}
	if CompareGrids(g, Grid{{Num(1)}}) != Differs || CompareGrids(g, g) != Same {
		t.Error("a spill of another size agrees, or the same does not")
	}
}

func sample(t *testing.T) []byte {
	w := NewWriter()
	w.Sheet("Data")
	w.Cell(1, 1, Str(" a<&_x0041_"), "")
	w.Cell(1, 2, Num(2.5), "0.00")
	w.Cell(1, 3, Boolean(true), "")
	w.Cell(1, 4, Err("#DIV/0!"), "")
	w.Formula(2, 1, "B1*2", Plain)
	w.Formula(2, 2, "SUM(B1:B2*2)", Legacy)
	w.Formula(2, 3, "SEQUENCE(2)", Dynamic)
	b, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	return b
}

func TestWriterAndReader(t *testing.T) {
	b, err := ReadBook(sample(t))
	if err != nil {
		t.Fatal(err)
	}
	s := b.Sheet("data")
	for at, want := range map[[2]int]string{{1, 1}: `" a<&_x0041_"`, {1, 2}: "2.5", {1, 3}: "TRUE", {1, 4}: "#DIV/0!"} {
		if got := s.Cells[at].V.String(); got != want {
			t.Errorf("%v: %s, want %s", at, got, want)
		}
	}
	if f := s.Cells[[2]int{1, 2}].Format; f != "0.00" {
		t.Errorf("format %q", f)
	}
	for at, want := range map[[2]int]string{{2, 1}: "plain B1*2", {2, 2}: "legacy SUM(B1:B2*2)", {2, 3}: "dynamic SEQUENCE(2)"} {
		c := s.Cells[at]
		if got := c.Kind.String() + " " + c.Formula; got != want {
			t.Errorf("%v: %s, want %s", at, got, want)
		}
	}
	if st := s.Cells[[2]int{2, 3}].Stored; st != "_xlfn.SEQUENCE(2)" {
		t.Errorf("stored as %s", st)
	}
	full, err := b.Inject(func(_ string, r, c int) (Value, bool) { return Num(7), r == 2 && c == 1 })
	if err != nil {
		t.Fatal(err)
	}
	b, _ = ReadBook(full)
	if v := b.Sheet("Data").Cells[[2]int{2, 1}].V.String(); v != "7" {
		t.Errorf("injected 7, read %s", v)
	}
	bare, _ := b.Strip()
	b, _ = ReadBook(bare)
	if v := b.Sheet("Data").Cells[[2]int{2, 1}].V; v.Kind != Blank {
		t.Errorf("stripped, still %s", v)
	}
}

func TestWriterKeepsOrder(t *testing.T) {
	w := NewWriter()
	w.Sheet("S")
	w.Cell(2, 1, Num(1), "")
	w.Cell(1, 2, Num(1), "")
	if _, err := w.Bytes(); err == nil {
		t.Error("cells out of order are written, which Excel calls damaged")
	}
}

func TestBroken(t *testing.T) {
	if s := Broken(sample(t)); s != "" {
		t.Errorf("a good workbook: %s", s)
	}
	w := NewWriter()
	w.Sheet("S")
	w.Tail = "<x:a/>"
	b, _ := w.Bytes()
	if s := Broken(b); !strings.Contains(s, `prefix "x"`) {
		t.Errorf("an undeclared prefix: %q", s)
	}
	w.Tail = "<a>\x01</a>"
	b, _ = w.Bytes()
	if Broken(b) == "" {
		t.Error("a control character passes")
	}
}

func TestHandEditsAreRefused(t *testing.T) {
	v, _ := ParseGrid("{1;2}")
	a := &Answers{Desktop: "d", Web: "w", Cases: []Case{{Family: "f", Cell: "B2", Formula: "SEQUENCE(2)", Dynamic: true, Want: v}}}
	got, err := ParseAnswers("f", a.Bytes())
	if err != nil || len(got.Cases) != 1 || got.Cases[0].Want.String() != "{1;2}" || !got.Cases[0].Dynamic {
		t.Fatalf("%+v, %v", got, err)
	}
	if _, err := ParseAnswers("f", []byte(strings.Replace(string(a.Bytes()), "{1;2}", "{1;3}", 1))); err == nil || !strings.Contains(err.Error(), "changed by hand") {
		t.Errorf("an edited answer: %v", err)
	}
	e := &EditAnswer{Source: "s", Asked: "x", Refused: []string{"line: why"}, After: []string{"sheet S", "A1\t1"}}
	back, err := ParseEditAnswer("e", e.Bytes())
	if err != nil || back.Refused[0] != "line: why" || strings.Join(back.After, "|") != "sheet S|A1\t1" {
		t.Fatalf("%+v, %v", back, err)
	}
	if _, err := ParseEditAnswer("e", []byte(strings.Replace(string(e.Bytes()), "A1\t1", "A1\t2", 1))); err == nil {
		t.Error("an edited edit is taken")
	}
}

// TestSecretStaysOut: a refused sign-in, and a dead server, say nothing of
// the secret.
func TestSecretStaysOut(t *testing.T) {
	const secret = "do-not-print-me"
	seen := false
	s := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		b, _ := io.ReadAll(r.Body)
		seen = seen || strings.Contains(string(b), secret)
		w.WriteHeader(401)
		w.Write([]byte(`{"error":"invalid_client","error_description":"` + secret + `"}`))
	}))
	g := &Graph{Base: s.URL, Login: s.URL, Timeout: time.Second, Tries: 2, Wait: func(time.Duration) {}, secret: secret}
	_, err := g.Open("a.xlsx", nil)
	if err == nil || strings.Contains(err.Error(), secret) || !seen {
		t.Errorf("refused: %v (secret sent: %v)", err, seen)
	}
	s.Close()
	if _, err = g.Open("a.xlsx", nil); err == nil || strings.Contains(err.Error(), secret) {
		t.Errorf("dead: %v", err)
	}
}

// TestOpenLeavesNothing: a file Excel refuses is deleted all the same.
func TestOpenLeavesNothing(t *testing.T) {
	deleted := false
	s := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch {
		case r.URL.Path == "/login":
			w.Write([]byte(`{"access_token":"t","expires_in":3600}`))
		case r.Method == "PUT":
			w.Write([]byte(`{"id":"1"}`))
		case r.Method == "DELETE":
			deleted = true
		default:
			w.WriteHeader(501)
			w.Write([]byte(`{"error":{"code":"FileCorruptTryRepair"}}`))
		}
	}))
	defer s.Close()
	g := &Graph{Base: s.URL, Login: s.URL + "/login", Timeout: time.Second, Tries: 2, Wait: func(time.Duration) {}}
	_, err := g.Ask("a.xlsx", nil)
	if code, ok := WillNotOpen(err); !ok || code != "FileCorruptTryRepair" || !deleted {
		t.Errorf("%v, deleted %v", err, deleted)
	}
}

func TestAnonymous(t *testing.T) {
	const core = `<dc:creator>Someone</dc:creator><cp:lastModifiedBy>Someone Else</cp:lastModifiedBy>`
	if got := person.ReplaceAllString(core, "$1$3"); strings.Contains(got, "Someone") {
		t.Error(got)
	}
	if got := savedAt.ReplaceAllString(`<x15ac:absPath url="/Users/a/" xmlns:x="y"/>`, "$1$3"); strings.Contains(got, "Users") {
		t.Error(got)
	}
}
