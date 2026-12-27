package xlsx

import (
	"fmt"
	"math/rand/v2"
	"os"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// readBook notes the cells a formula reads. It stands on sheet T, as an
// array formula or not.
type readBook struct {
	*gridBook
	array bool
	check func(sheet string, row, col int)
}

func (b *readBook) Cell(sheet string, row, col int) (engine.Value, string) {
	b.check(sheet, row, col)
	v, _ := b.gridBook.Cell(sheet, row, col)
	return v, ""
}

func (b *readBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	if b.array && sheet == "T" {
		return row, col, engine.Area{R1: row, C1: col, R2: row, C2: col}, true
	}
	return 0, 0, engine.Area{}, false
}

// joinedRanges makes ranges whose ends are worked out, in every way a formula
// can work out a reference.
func joinedRanges(n int) []string {
	g := rand.New(rand.NewPCG(7, 7))
	of := func(xs ...string) string { return xs[g.IntN(len(xs))] }
	cell := func() string { return of("D!A1", "D!B2", "D!$C$3", "D!G4", "D!H8", "D!E5") }
	block := func() string { return of("D!A1:A8", "D!A1:C8", "D!G:G", "D!B2:H8", "D!1:1", "Nums") }
	var end func(deep int) string
	end = func(deep int) string {
		if deep == 0 {
			return cell()
		}
		switch g.IntN(9) {
		case 0:
			return "INDEX(" + block() + "," + of("1", "2", "3") + ")"
		case 1:
			return "INDEX(" + block() + ",MATCH(5,D!A:A,0))"
		case 2:
			return "IF(D!A1" + of("=", "<>") + "1," + end(deep-1) + "," + end(deep-1) + ")"
		case 3:
			return "CHOOSE(" + of("1", "2") + "," + end(deep-1) + "," + end(deep-1) + ")"
		case 4:
			return "XLOOKUP(" + of("1", "5") + ",D!A1:A8," + of("D!G1:G8", "D!B1:B8", "D!B1:G8") + ")"
		case 5:
			return "(" + end(deep-1) + ")"
		case 6:
			return "IFERROR(" + end(deep-1) + "," + cell() + ")"
		case 7:
			return "TAKE(" + block() + "," + of("1", "-1", "3") + ")"
		}
		return cell()
	}
	var out []string
	for range n {
		r := end(g.IntN(3)) + of(":", ":", ":", " : ") + end(1+g.IntN(2))
		if g.IntN(6) == 0 {
			r += ":" + end(g.IntN(2))
		}
		switch g.IntN(6) {
		case 0:
			r = "LET(x," + end(1) + ",SUM(x:" + end(1) + "))"
		case 1:
			r = "SUMIF(" + r + ",1," + cell() + ")"
		case 2:
			r = "COUNTIF(" + r + ",\">1\")+SUM(D!A1)"
		default:
			r = "SUM(" + r + ")"
		}
		out = append(out, r)
	}
	return out
}

// TestReadsAreListed computes every recorded formula, and ranges with ends
// worked out in every way, noting the cells the engine reads: each must be in
// what sheets says the formula reads. One that is not is a result left as it
// was when that cell changes.
func TestReadsAreListed(t *testing.T) {
	data, err := os.ReadFile("testdata/excel-typed.txt")
	if err != nil {
		t.Fatal(err)
	}
	answers, err := excel.ParseTyped(data)
	if err != nil {
		t.Fatal(err)
	}
	wb, _, _, err := parse(typedBook(t))
	if err != nil {
		t.Fatal(err)
	}
	var texts []string
	for _, x := range answers.Typed {
		texts = append(texts, x.Formula)
	}
	texts = append(texts, joinedRanges(3000)...)
	const parts = 6
	for p := range parts {
		t.Run(fmt.Sprint(p), func(t *testing.T) {
			t.Parallel()
			rs := wbResolver(wb)
			followed, of, bad := 0, 0, 0
			for i, text := range texts {
				if i%parts != p {
					continue
				}
				of++
				f := &formulaAt{sheet: "T", row: 5, col: 30, text: formula.FromFile(formula.ToFile(text))}
				calc := rs.calcText(f)
				refs, ok := rs.ranges(f.sheet, f.row, f.col, formula.DepsOf(calc), 0)
				if !ok {
					continue // computed again whatever changes
				}
				followed++
				// One that hangs is named, and does not wait for go test's own limit.
				slow := time.AfterFunc(time.Minute, func() { panic("=" + text + " is not computed in a minute") })
				for _, array := range []bool{false, true} {
					// Check each read in place. A whole column would otherwise
					// build a million-entry map just to find its first omission.
					missed := false
					b := &readBook{&gridBook{wb: wb}, array, func(sheet string, row, col int) {
						if missed || slices.ContainsFunc(refs, func(r formula.Ref) bool {
							return r.Range.Contains(row, col) && strings.EqualFold(r.Sheet, sheet)
						}) {
							return
						}
						missed = true
						if bad++; bad < 10 {
							t.Errorf("=%s reads %v, which is not in what it is said to read: %v", text, keyOf(sheet, row, col), refs)
						}
					}}
					engine.New(b).Eval(f.sheet, f.row, f.col, calc)
				}
				slow.Stop()
			}
			t.Logf("%d formulas of %d followed", followed, of)
			if followed < of*8/10 {
				t.Error("too few to say much")
			}
		})
	}
}
