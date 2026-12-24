package cli

import (
	"archive/zip"
	"bytes"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

func TestParseScript(t *testing.T) {
	src := `# build
sheets write Data!A1 -i in.csv

set Data!F1 'Margin %' Data!F2 '=E2/D2'
write Data!G1 <<END
a	b
=1+2	x
END
write Data!H1 <<'EOF'
literal $x
EOF
write Data!I1 << DONE
1
DONE
	write Data!J1 <<-T
		tabbed
	T
write Data!K1 < data.tsv
write Data!L1 <data.tsv
style A1:F1 \
  bold fill=lightblue
set A1 '<<not a heredoc'
`
	steps, err := parseScript(src)
	if err != nil {
		t.Fatal(err)
	}
	type want struct {
		line  int
		args  string
		input string
		from  string
	}
	exp := []want{
		{2, "write|Data!A1|-i|in.csv", "", ""},
		{4, "set|Data!F1|Margin %|Data!F2|=E2/D2", "", ""},
		{5, "write|Data!G1", "a\tb\n=1+2\tx\n", ""},
		{9, "write|Data!H1", "literal $x\n", ""},
		{12, "write|Data!I1", "1\n", ""},
		{15, "write|Data!J1", "tabbed\n", ""},
		{18, "write|Data!K1", "", "data.tsv"},
		{19, "write|Data!L1", "", "data.tsv"},
		{20, "style|A1:F1|bold|fill=lightblue", "", ""},
		{22, "set|A1|<<not a heredoc", "", ""},
	}
	if len(steps) != len(exp) {
		t.Fatalf("%d steps, want %d: %+v", len(steps), len(exp), steps)
	}
	for i, st := range steps {
		got := want{st.line, strings.Join(st.args, "|"), string(st.input), st.from}
		if !reflect.DeepEqual(got, exp[i]) {
			t.Errorf("step %d = %+v, want %+v", i, got, exp[i])
		}
	}
	if steps[8].text != "style A1:F1" {
		t.Errorf("text of a continued line = %q", steps[8].text)
	}
	for _, bad := range []string{"write A1 <<END\nno end\n", "set A1 'open\n", "write A1 <<\n"} {
		if _, err := parseScript(bad); err == nil {
			t.Errorf("parseScript(%q): no error", bad)
		}
	}
}

func TestNegatives(t *testing.T) {
	a := &app{}
	root := a.root()
	for in, want := range map[string]string{
		"set b.xlsx A1 -5":                        "set b.xlsx A1 -5",
		"set b.xlsx A1 5":                         "set b.xlsx A1 5",
		"set --raw b.xlsx A1 -5":                  "set --raw -- b.xlsx A1 -5",
		"set b.xlsx A1 -5 --json":                 "set --json -- b.xlsx A1 -5",
		"cond b.xlsx B2:B9 between -5 and 5 bold": "cond -- b.xlsx B2:B9 between -5 and 5 bold",
		"validate b.xlsx B2 whole > -1 --error x": "validate --error x -- b.xlsx B2 whole > -1",
		"write b.xlsx -i f.tsv":                   "write b.xlsx -i f.tsv",
		"set b.xlsx A1 -- -5":                     "set b.xlsx A1 -- -5",
		"sheet add b.xlsx -1":                     "sheet add -- b.xlsx -1",
	} {
		got := strings.Join(negatives(root, strings.Fields(in)), " ")
		if in == "set b.xlsx A1 -5" {
			want = "set -- b.xlsx A1 -5"
		}
		if got != want {
			t.Errorf("negatives(%q) = %q, want %q", in, got, want)
		}
	}
}

func TestNumberedGroups(t *testing.T) {
	for in, want := range map[string]string{
		"$1TH":     "${1}TH",
		"$2 $1":    "${2} ${1}",
		"$$1":      "$$1",
		"${name}x": "${name}x",
		"cost: $":  "cost: $",
		"$12a":     "${12}a",
		"a$$$1":    "a$$${1}",
	} {
		if got := numberedGroups(in); got != want {
			t.Errorf("numberedGroups(%q) = %q, want %q", in, got, want)
		}
	}
}

// The lines of a batch leave the file on disk they leave one by one, and what
// one of them says of the file in between is said of a whole one.
func TestDoOnDisk(t *testing.T) {
	book, err := os.ReadFile("../xlsx/testdata/tables.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	wb, err := xlsx.ReadBytes(book)
	if err != nil {
		t.Fatal(err)
	}
	s := grid.QuoteSheet(wb.Sheets[0].Name)
	lines := [][]string{{"cols", "insert", s + "!B"}, {"set", s + "!B9", "=1+1", s + "!B10", "x"}, {"info"}, {"style", s + "!A9:B10", "bold"}, {"info"}, {"rows", "insert", s + "!9"}}
	dir := t.TempDir()
	alone, batch := filepath.Join(dir, "a", "book.xlsx"), filepath.Join(dir, "b", "book.xlsx")
	for _, f := range []string{alone, batch} {
		if err := os.MkdirAll(filepath.Dir(f), 0o755); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(f, book, 0o644); err != nil {
			t.Fatal(err)
		}
	}
	args := []string{"do", batch}
	var said []string
	for _, l := range lines {
		cmd := []string{l[0]}
		rest := l[1:]
		if l[0] == "cols" || l[0] == "rows" {
			cmd, rest = l[:2], l[2:]
		}
		out, code := runCLI("", append(append(append([]string{}, cmd...), alone), rest...)...)
		if code != 0 {
			t.Fatalf("%v: %s", l, out)
		}
		if l[0] == "info" {
			before, _, _ := strings.Cut(out, "next: ") // a hint, which a batch leaves out
			said = append(said, before)
		}
		words := make([]string, len(l))
		for i, w := range l {
			words[i] = shellQuote(w)
		}
		args = append(args, strings.Join(words, " "))
	}
	out, code := runCLI("", args...)
	if code != 0 {
		t.Fatal(out)
	}
	for _, info := range said {
		if !strings.Contains(out, info) {
			t.Errorf("in the batch, info does not say\n%s\nbut\n%s", info, out)
		}
	}
	a, err := os.ReadFile(alone)
	if err != nil {
		t.Fatal(err)
	}
	b, err := os.ReadFile(batch)
	if err != nil {
		t.Fatal(err)
	}
	if err := xlsxtest.SameSpelledOut(b, a); err != nil {
		t.Error(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		t.Fatal(err)
	}
	for _, f := range zr.File {
		if f.Method != zip.Deflate || f.Comment != "" {
			t.Errorf("%s is not as a file on disk has it", f.Name)
		}
	}
}
