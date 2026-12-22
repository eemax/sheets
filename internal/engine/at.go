package engine

import (
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Excel 365 shows a plain formula with an @ wherever it takes one value of
// several, though the file has none: =VLOOKUP(A:A,D:E,2,0) from a program
// that writes files for older Excel reads =VLOOKUP(@A:A,D:E,2,0). Typed so,
// it is stored as it was; typed without, as a dynamic array.

// Shown is a cell's formula as Excel shows it, without its =: "" where the
// cell has none.
func Shown(wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	c := s.At(row, col)
	if c == nil || c.Formula == "" {
		return ""
	}
	for _, a := range s.Arrays {
		if a.Contains(row, col) {
			return formula.ShowAt(c.Formula)
		}
	}
	return WithAt(c.Formula, wb.Defined(s.Name))
}

// WithAt is the text of a plain formula with the @ Excel shows. Where no @
// says what the formula does (=SUM(ABS(IF({1;2},A2:A9)))), it is as it was.
func WithAt(text string, define func(name string) (string, bool)) string {
	shown := formula.ShowAt(text)
	was := formula.ToFile(text)
	if !mayStore(text) {
		return shown
	}
	now := shown
	for range 100 {
		shapes, from := formula.TableShapesFrom(now)
		n, err := Parse(shapes)
		if err != nil || n.kind == nUnion {
			return shown
		}
		s := storing{define: define}
		if k := s.kind(n, place{}); k == single && !s.dynamic {
			break
		} else if s.spot == nil {
			s.spot = n
		}
		at := from(s.spot.at - 1)
		if strings.HasPrefix(now[at:], "@") {
			return shown
		}
		now = now[:at] + "@" + now[at:]
	}
	stored := formula.ToFile(now)
	if now != shown {
		if stored = formula.WithoutSingle(stored, NeededSingles(formula.TableShapes(stored))); stored != was {
			return shown
		}
	}
	return now
}

// mayStore tells whether a formula may give several values: it has a range,
// a name, an array, or a call of a function that gives one.
func mayStore(text string) bool {
	if strings.ContainsAny(text, ":#[{ ") {
		return true
	}
	for i := 0; i < len(text); i++ {
		c := text[i]
		letter := c|0x20 >= 'a' && c|0x20 <= 'z' || c == '_' || c == '\\' || c >= 0x80
		if !letter {
			continue
		}
		_, n, ok := refAt(text[i:])
		if ok {
			i += n - 1
			continue
		}
		return true
	}
	return false
}
