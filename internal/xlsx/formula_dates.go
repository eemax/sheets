package xlsx

import (
	"cmp"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
)

// A date look belongs to typing, not recalculation. Keep only candidates
// until the other looks have settled: even a reference to a later cell in
// the same write can then take its date format. Never guess from a serial.
type dateFormulas map[cellKey]dateFormula

type dateFormula struct {
	kind grid.FormatKind
	from cellKey
}

func (d *dateFormulas) typed(k cellKey, v input.Value) {
	delete(*d, k)
	if !v.Entered || v.Formula == "" || v.Plain {
		return
	}
	kind, ref := formula.DateResult(v.Formula)
	if kind == grid.General && ref.Range.R1 == 0 {
		return
	}
	if *d == nil {
		*d = dateFormulas{}
	}
	(*d)[k] = dateFormula{kind, keyOf(cmp.Or(ref.Sheet, k.sheet), ref.Range.R1, ref.Range.C1)}
}

func (d dateFormulas) moved(move func(cellKey) (cellKey, bool)) dateFormulas {
	if len(d) == 0 {
		return nil
	}
	out := dateFormulas{}
	for k, f := range d {
		if now, ok := move(k); ok {
			if f.from.row != 0 {
				if f.from, ok = move(f.from); !ok {
					continue
				}
			}
			out[now] = f
		}
	}
	return out
}

// apply follows chains once, in either direction, stopping at any number
// format already chosen. A circle of General cells stays General.
func (d dateFormulas) apply(wb *grid.Workbook, code func(cellKey) string, put func(cellKey, string) error, note func(string)) error {
	if len(d) == 0 {
		return nil
	}
	done := map[cellKey]grid.FormatKind{}
	var dates, chain []cellKey
	for k := range d {
		chain = chain[:0]
		kind := grid.General
		for {
			if known, ok := done[k]; ok {
				kind = known
				break
			}
			if c := code(k); c != "General" {
				kind = grid.ClassifyFormat(c).Kind
				break
			}
			f, ok := d[k]
			if !ok {
				break
			}
			done[k] = grid.General
			chain = append(chain, k)
			if f.kind != grid.General {
				kind = f.kind
				break
			}
			k = f.from
		}
		if kind == grid.Date || kind == grid.DateTime {
			for _, at := range chain {
				done[at] = kind
			}
			dates = append(dates, chain...)
		}
	}
	if len(dates) == 0 {
		return nil
	}
	// Both the report and the styles made must be in a stable order.
	slices.SortFunc(dates, func(a, b cellKey) int {
		return cmp.Or(strings.Compare(a.sheet, b.sheet), a.row-b.row, a.col-b.col)
	})
	var first []string
	for _, k := range dates {
		if err := put(k, style.NumFmt(grid.Format{Kind: done[k]}, false)); err != nil {
			return err
		}
		if len(first) < 5 {
			first = append(first, grid.QuoteSheet(wb.Sheet(k.sheet).Name)+"!"+grid.CellName(k.row, k.col))
		}
	}
	if n := len(dates) - len(first); n > 0 {
		first = append(first, fmt.Sprintf("%d more", n))
	}
	note("applied a date format as Excel does: " + strings.Join(first, ", "))
	return nil
}

func (e *Editor) formatDates() error {
	return e.dates.apply(e.wb, func(k cellKey) string {
		sh := e.wb.Sheet(k.sheet)
		if sh == nil {
			return "" // no such sheet
		}
		if !e.changed.has(k) && !e.handed.has(k) && !e.structural && len(e.given) == 0 {
			c := sh.Get(k.row, k.col)
			return plainCode(e.wb.FormatOf(&c).Code)
		}
		id, err := e.styleAt(sh.Name, k.row, k.col)
		if err != nil {
			return "" // not known to be General
		}
		return e.xfsNow().code(id)
	}, func(k cellKey, code string) error {
		return e.applyNumFmt(e.wb.Sheet(k.sheet).Name, grid.CellName(k.row, k.col), code)
	}, e.note)
}

// A streaming edit has the looks of the cells it wrote in cur, and the
// rest in the workbook as opened. A sheet without any styles may not
// need even the style book until the first date.
func (s *StreamEditor) formatDates(d dateFormulas, cur map[string]map[[2]int]int, out map[string]*newLooks, sb *styleBook) (*styleBook, error) {
	err := d.apply(s.wb, func(k cellKey) string {
		if s.edit(k.sheet, k.row, k.col) != nil {
			if cur[k.sheet] == nil {
				return "General"
			}
			return sb.x.code(cur[k.sheet][[2]int{k.row, k.col}])
		}
		c := s.cellNow(k.sheet, k.row, k.col)
		return plainCode(s.wb.FormatOf(&c).Code)
	}, func(k cellKey, code string) error {
		var err error
		if sb == nil {
			styles, theme := s.styleParts()
			if sb, err = s.styleBook(styles, theme); err != nil {
				return err
			}
		}
		at := [2]int{k.row, k.col}
		id, err := sb.numFmt(cur[k.sheet][at], code)
		if err != nil {
			return err
		}
		if cur[k.sheet] == nil {
			cur[k.sheet] = map[[2]int]int{}
		}
		cur[k.sheet][at] = id
		if out[k.sheet] == nil {
			out[k.sheet] = &newLooks{}
		}
		if out[k.sheet].styles == nil {
			out[k.sheet].styles = map[[2]int]string{}
		}
		out[k.sheet].styles[at] = strconv.Itoa(id)
		return nil
	}, s.note)
	return sb, err
}
