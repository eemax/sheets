package sheets

import (
	"strings"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
)

// A Pivot is a pivot table. Area includes its blank cells and report filters:
// Excel owns them too. Row2 is zero if the file gave no readable location.
type Pivot struct {
	Name string
	Area Area
	// Stale means the source differs from the saved cache, the file marks
	// the cache invalid, or the source changed since opening and there is
	// no cache to compare. Refresh the table in Excel for current figures.
	Stale bool
	// Unknown says why freshness cannot be told. Only when it is empty
	// and Stale is false did the source agree with the saved records.
	Unknown string
}

// Pivots lists the workbook's pivot tables in sheet order. It compares
// stored values, not a fresh calculation: only Excel refreshes a pivot.
// A cache can be as large as its source, so View does not ask for this.
func (w *Workbook) Pivots() (pivots []Pivot, err error) {
	defer w.caught(&err)
	wb, err := w.grid()
	if err != nil {
		return nil, err
	}
	// A cache shared among several tables needs only one comparison.
	seen := map[string]Pivot{}
	for _, sh := range wb.Sheets {
		for _, p := range sh.Pivots {
			work.Poll()
			at := areaOf(sh.Name, p.Range)
			if p.Problem != "" {
				pivots = append(pivots, Pivot{Name: p.Name, Area: at, Unknown: p.Problem})
				continue
			}
			key := strings.ToLower(p.Cache)
			result, ok := seen[key]
			if !ok {
				sheet, cells, changed, why := cli.PivotSource(w.pivotBase, wb, p)
				result.Unknown = why
				if why == "" {
					result.Stale, result.Unknown, err = w.state.PivotAge(p.Cache, sheet, cells, wb.Date1904)
					if err != nil {
						return nil, err
					}
					if changed && result.Unknown != "" {
						result.Stale, result.Unknown = true, ""
					}
				}
				seen[key] = result
			}
			result.Name, result.Area = p.Name, at
			pivots = append(pivots, result)
		}
	}
	return pivots, nil
}

// A producer may omit the cache records altogether. Keep the opening
// grid in that case too, so that an edit to the source can still be told
// from an edit beside it. No chain of intermediate versions is kept.
func (w *Workbook) nextVersion(st *xlsx.State) (*Workbook, error) {
	next := &Workbook{name: w.name, kind: w.kind, state: st, pivotBase: w.pivotBase}
	if w.kind == "xlsx" && next.pivotBase == nil {
		wb, err := w.grid()
		if err != nil {
			return nil, err
		}
		next.pivotBase = &grid.Workbook{} // no pivots: do not keep the original
		for _, sh := range wb.Sheets {
			if len(sh.Pivots) != 0 {
				next.pivotBase = wb
				break
			}
		}
	}
	return next, nil
}
