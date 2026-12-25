package xlsx

import (
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// Sight is what the workbook looks like, read once. Of a state typed into it is
// that of the state before with the cells written, so that a sheet can be drawn
// anew after a typed cell without its file.
func (st *State) Sight() (*Sight, error) {
	st.sightMu.Lock()
	defer st.sightMu.Unlock()
	if st.sight != nil || st.sightErr != nil {
		return st.sight, st.sightErr
	}
	st.mu.Lock()
	q := st.quick
	st.mu.Unlock()
	st.factsMu.Lock()
	f := st.facts
	st.factsMu.Unlock()
	if q != nil && f != nil {
		if was, err := q.prev.Sight(); err == nil {
			if sight, err := was.typed(q, f); err == nil {
				st.sight = sight
				return sight, nil
			}
		}
	}
	data, rowless, err := st.side()
	if err != nil {
		return nil, err
	}
	parts := st.sightParts()
	if rowless && !st.tellRows(parts) {
		// A sheet whose rows the cells tell nothing of: its package has none, and would say
		// that no row is hidden, grouped or of a height.
		if data, err = st.now(); err != nil {
			return nil, err
		}
		parts = nil
	}
	sight, err := sightsOf(data, parts, "", true)
	if fault.Ended(err) {
		return nil, err
	}
	st.sight, st.sightErr = sight, err
	return st.sight, st.sightErr
}

// typed is a sight with the cells of an edit as they are after it; f is what is
// known of the workbook then.
func (s *Sight) typed(q *quickEdit, f *facts) (*Sight, error) {
	out := *s
	if q.styling != nil {
		out.looks = nil
		if err := out.readLooks(f.p, f.stylesPart); err != nil {
			return nil, err
		}
	}
	out.Sheets = slices.Clone(s.Sheets)
	for i := range out.Sheets {
		sh := &out.Sheets[i]
		k := strings.ToLower(sh.Name)
		edits := q.edits[k]
		cells := q.wb.Sheet(sh.Name)
		if len(edits) == 0 || cells == nil {
			continue
		}
		rows := map[int]bool{}
		for pos := range edits {
			rows[pos[0]] = true
		}
		looks := f.looks[k].rowsOf(rows)
		st := *sh.cells
		st.rows, st.kinds = slices.Clone(st.rows), slices.Clip(st.kinds)
		for _, row := range slices.Sorted(maps.Keys(rows)) {
			var runs []sightRun
			if rl := looks.rows[row]; rl != nil {
				for _, col := range slices.Sorted(maps.Keys(rl.cells)) {
					style := uint32(rl.cells[col]) << 1
					if c := cells.At(row, col); c == nil || c.IsEmpty() {
						style++
					}
					if n := len(runs) - 1; n >= 0 && int(runs[n].to) == col-1 && runs[n].style == style {
						runs[n].to++
					} else {
						runs = append(runs, sightRun{uint16(col), uint16(col), style})
					}
				}
			}
			kind := uint32(len(st.kinds))
			st.kinds = append(st.kinds, runs)
			at, there := slices.BinarySearchFunc(st.rows, row, func(r sightRow, n int) int { return int(r.row) - n })
			if there {
				st.rows[at].kind = kind
			} else {
				st.rows = slices.Insert(st.rows, at, sightRow{int32(row), kind, -1})
			}
		}
		sh.cells = &st
	}
	return &out, nil
}

// Rules are the conditional formats of a sheet, as SheetRules reads them. No
// typed cell changes them.
func (st *State) Rules(sheet string) ([]Rule, error) {
	st.mu.Lock()
	q := st.quick
	st.mu.Unlock()
	if q != nil {
		return q.prev.Rules(sheet)
	}
	st.rulesMu.Lock()
	defer st.rulesMu.Unlock()
	k := strings.ToLower(sheet)
	if rs, ok := st.rules[k]; ok {
		return rs, nil
	}
	data, _, err := st.side()
	if err != nil {
		return nil, err
	}
	var rs []Rule
	if part := st.sightParts()[sheet]; part != nil && part.err == nil {
		rs, err = rulesOf(data, part)
	} else {
		rs, err = SheetRules(data, sheet)
	}
	if err != nil {
		return nil, err
	}
	if st.rules == nil {
		st.rules = map[string][]Rule{}
	}
	st.rules[k] = rs
	return rs, nil
}

// tellRows tells whether parts have the rows of every sheet.
func (st *State) tellRows(parts map[string]*sightPart) bool {
	wb, err := st.Grid()
	return err == nil && !slices.ContainsFunc(wb.Sheets, func(sh *grid.Sheet) bool { return parts[sh.Name] == nil })
}

// sightParts are what the reading of the cells found for a Sight, by sheet.
func (st *State) sightParts() map[string]*sightPart {
	_, lays, err := st.laid()
	if err != nil {
		return nil // Sights and SheetRules say what they find
	}
	out := map[string]*sightPart{}
	for name, l := range lays {
		if s := l.sighted(); s != nil {
			out[name] = s
		}
	}
	return out
}

// PaintOn works out what rules paint on a sheet, over cells with their results.
func PaintOn(wb *grid.Workbook, rules []Rule, sheet string) *Painting {
	return Paint(wb, slices.Clone(rules), sheet, grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols})
}
