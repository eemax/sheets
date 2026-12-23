package excel

import (
	"crypto/sha256"
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// TypedFile holds what desktop Excel did with each formula of the case lists
// typed into a cell, from the repo's root.
const TypedFile = "internal/xlsx/testdata/excel-typed.txt"

// Typed is a formula entered as a person types it, and what Excel made of it.
type Typed struct {
	Formula string
	Kind    FormulaKind // Plain or Dynamic; Constant for one Excel refused
	Shows   Grid
	// Stored is the formula in Excel's file, and Refused what Excel said of one
	// it did not take: neither is recorded.
	Stored, Refused string
}

// TypedAnswers are all of them, as recorded.
type TypedAnswers struct {
	Source string
	Typed  []Typed
}

// TypedCell is where the i'th formula of a sheet of typed ones stands:
// column B, with room below to spill.
func TypedCell(i int) (row, col int) { return 2 + i*spillRoom, 2 }

// TypedFormulas are the formulas of the case lists, each once, in order. One
// that builds a text too long for Excel is left out: see the traps in
// docs/excel-oracle.md.
func TypedFormulas(cases []Case) []string {
	seen := map[string]bool{}
	var out []string
	for _, c := range cases {
		if !seen[c.Formula] && !strings.Contains(c.Formula, "2147483647") && !strings.Contains(c.Formula, "\n") {
			seen[c.Formula] = true
			out = append(out, c.Formula)
		}
	}
	return out
}

// Type has Excel take formulas as typed (formula2), on a sheet T of their own
// beside the data.
func (d *Desktop) Type(data *Data, formulas []string) ([]Typed, error) {
	w := NewWriter()
	w.Kept = true
	w.data(data, true)
	w.Sheet("T")
	book, err := w.Bytes()
	if err != nil {
		return nil, err
	}
	var lines strings.Builder
	// Calculated once, at the end (Edit does): after each formula typed, it
	// takes ten times as long. The setting is Excel's, not the workbook's.
	lines.WriteString("set s to worksheet \"T\" of wb\nset was to calculation\nset screen updating to false\nset calculation to calculation manual\n")
	quote := strings.NewReplacer(`\`, `\\`, `"`, `\"`)
	for i, f := range formulas {
		r, c := TypedCell(i)
		fmt.Fprintf(&lines, "try\nset formula2 of range \"%s\" of s to \"=%s\"\non error m\nset res to res & \"%d \" & m & linefeed\nend try\n", grid.CellName(r, c), quote.Replace(f), i)
	}
	lines.WriteString("set calculation to was\nset screen updating to true\n")
	saved, res, err := d.Edit("typed.xlsx", book, lines.String(), "")
	if err != nil {
		return nil, err
	}
	b, err := ReadBook(saved)
	if err != nil {
		return nil, err
	}
	s := b.Sheet("T")
	if s == nil {
		return nil, errors.New("Excel saved no sheet T")
	}
	refused := map[string]string{}
	for _, l := range strings.Split(res, "\n") {
		at, said, _ := strings.Cut(l, " ")
		refused[at] = said
	}
	out := make([]Typed, len(formulas))
	for i, f := range formulas {
		r, c := TypedCell(i)
		out[i].Formula = f
		x := s.Cells[[2]int{r, c}]
		if x == nil || x.Kind != Plain && x.Kind != Dynamic {
			out[i].Shows, out[i].Refused = One(Value{}), refused[fmt.Sprint(i)]
			continue
		}
		out[i].Stored = x.Stored
		out[i].Kind, out[i].Shows = x.Kind, s.Result(r, c)
		if len(out[i].Shows) > spillRoom {
			out[i].Shows = out[i].Shows[:spillRoom]
		}
	}
	return out, nil
}

const typedHead = `# What desktop Excel does with each formula of the case lists typed into a cell,
# recorded by scripts/oracle.sh record-typed: how it stores it (plain, or as a
# dynamic array; constant: it refused it), the formula, and what it shows. Never edit
# this file by hand (docs/excel-oracle.md): the sum is of everything below it.
`

// Bytes writes them.
func (a *TypedAnswers) Bytes() []byte {
	var b strings.Builder
	fmt.Fprintf(&b, "desktop\t%s\n", a.Source)
	for _, t := range a.Typed {
		fmt.Fprintf(&b, "%s\t=%s\t%s\n", t.Kind, t.Formula, t.Shows)
	}
	return []byte(fmt.Sprintf("%ssum\t%x\n%s", typedHead, sha256.Sum256([]byte(b.String())), b.String()))
}

// ParseTyped reads them, and refuses a file changed by hand.
func ParseTyped(data []byte) (*TypedAnswers, error) {
	_, rest, ok := strings.Cut(string(data), "\nsum\t")
	sum, body, ok2 := strings.Cut(rest, "\n")
	if !ok || !ok2 || fmt.Sprintf("%x", sha256.Sum256([]byte(body))) != sum {
		return nil, errors.New("the typed formulas' sum is wrong: the file was changed by hand. Record it again (docs/excel-oracle.md)")
	}
	a := &TypedAnswers{}
	for _, l := range strings.Split(strings.TrimSuffix(body, "\n"), "\n") {
		f := strings.Split(l, "\t")
		if f[0] == "desktop" {
			a.Source = f[1]
			continue
		}
		if len(f) != 3 {
			return nil, fmt.Errorf("want a kind, a formula and a result: %s", l)
		}
		g, err := ParseGrid(f[2])
		if err != nil {
			return nil, err
		}
		t := Typed{Formula: f[1][1:], Shows: g}
		switch f[0] {
		case Plain.String():
			t.Kind = Plain
		case Dynamic.String():
			t.Kind = Dynamic
		}
		a.Typed = append(a.Typed, t)
	}
	return a, nil
}
