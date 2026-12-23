package lint

import (
	"fmt"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
)

// staleFilters finds rows that no longer stand as the filter over them would
// have them: whoever reads the rows shown reads too much, or too little.
func staleFilters(wb *grid.Workbook, s *grid.Sheet) []Finding {
	var out []Finding
	for _, on := range filter.InUse(wb, s) {
		show, hide, ok := on.Stale()
		if !ok || len(show)+len(hide) == 0 {
			continue
		}
		var cells []string
		for _, n := range append(append([]int{}, hide...), show...) {
			cells = append(cells, grid.CellName(n, on.Ref.C1))
		}
		out = append(out, Finding{Rule: "stale-filter", Severity: Warning, Sheet: s.Name, Cells: cells, row: on.Ref.R1, col: on.Ref.C1,
			Message: fmt.Sprintf("filter on %s (%s): %s; sheets filter <file> %s --reapply judges the rows again", on.Ref, on.Words(), filter.StaleWords(show, hide), on.Target())})
	}
	return out
}
