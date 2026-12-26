package analyze

import (
	"math"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

var (
	totalLabel = regexp.MustCompile(`(?i)^\s*(grand\s+)?(total|totals|sum|subtotal|sub-total)\b`)
	// onlyTotal is a label that says total and nothing else: "Total Energies" is a customer.
	onlyTotal = regexp.MustCompile(`(?i)^\s*(grand\s+)?(total|totals|sum|subtotal|sub-total)\s*[:.=]?\s*$`)
)

// IsTotal tells whether a row sums up the rows above it that are given, by its figures: it
// holds sums and no other number, or it is labelled a total and holds a formula over those
// rows, or typed numbers that are their sum. A label that begins with Total makes none of a
// row that holds figures of its own; one that says Total and nothing else does.
func IsTotal(wb *grid.Workbook, s *grid.Sheet, row int, above grid.Range) bool {
	sums, over, other, typed, added := 0, 0, 0, 0, 0
	label := ""
	first := true
	s.Each(grid.Range{R1: row, C1: above.C1, R2: row, C2: above.C2}, func(_, col int, c *grid.Cell) {
		if first {
			first = false
			if c.Kind == grid.Text && c.Formula == "" {
				label = c.Text
			}
		}
		switch {
		case c.Formula != "":
			if u := strings.ToUpper(strings.TrimSpace(c.Formula)); strings.HasPrefix(u, "SUM(") || strings.HasPrefix(u, "SUBTOTAL(") {
				sums++
			} else if c.Kind == grid.Number {
				other++
			}
			if readsAbove(s, row, col, c.Formula, above) {
				over++
			}
		case c.Kind == grid.Number:
			other++
			typed++
			if totalLabel.MatchString(label) && isSum(wb, s, c.Num, grid.Range{R1: above.R1, C1: col, R2: min(above.R2, row-1), C2: col}) {
				added++
			}
		}
	})
	switch {
	case sums > 0 && other == 0:
		return true
	case !totalLabel.MatchString(label):
		return false
	}
	return over > 0 || added > 0 || onlyTotal.MatchString(label) || other+sums == 0
}

// readsAbove tells whether a formula takes in rows of its block above its own, and not as the one above it
// does: a balance adds to that of the row before, in every row.
func readsAbove(s *grid.Sheet, row, col int, f string, above grid.Range) bool {
	if before := s.At(row-1, col); before != nil && before.Formula != "" && formula.Shift(before.Formula, 1, 0) == f {
		return false
	}
	if strings.Contains(f, "[") { // a table's column
		return !strings.Contains(f, "[@") && !strings.Contains(strings.ToUpper(f), "[#THIS ROW]")
	}
	over := false
	for _, u := range formula.RefUses(f) {
		switch {
		case u.Sheet != "" && !strings.EqualFold(u.Sheet, s.Name):
		case u.Range.R1 <= row && u.Range.R2 >= row:
			return false // what it is about is its own row
		case !u.Range.Intersect(grid.Range{R1: 1, C1: above.C1, R2: row - 1, C2: above.C2}).Empty():
			over = true
		}
	}
	return over
}

// isSum tells whether a typed number is what those of a column add up to, in as many
// decimals as it has.
func isSum(wb *grid.Workbook, s *grid.Sheet, n float64, above grid.Range) bool {
	sum, of := 0.0, 0
	for r := above.R1; r <= above.R2; r++ {
		switch c := wb.Value(s, r, above.C1); {
		case c == nil:
		case c.Pending:
			return false
		case c.Kind == grid.Number:
			sum += c.Num
			of++
		}
	}
	decimals := 0
	if _, d, ok := strings.Cut(strconv.FormatFloat(n, 'f', -1, 64), "."); ok {
		decimals = len(d)
	}
	return of > 1 && math.Abs(sum-n) <= max(.5000001*math.Pow(10, -float64(decimals)), math.Abs(n)*1e-12)
}

// TotalNamed names a total row by its number and its label: "row 9 (Total)".
func TotalNamed(s *grid.Sheet, row int, in grid.Range) string {
	for col := in.C1; col <= in.C2; col++ {
		if c := s.At(row, col); c != nil && c.Kind == grid.Text && strings.TrimSpace(c.Text) != "" {
			return "row " + strconv.Itoa(row) + " (" + grid.Truncate(grid.Escape(strings.TrimSpace(c.Text)), 30) + ")"
		}
	}
	return "row " + strconv.Itoa(row)
}

// LeftOut names the total row that ends a table right below r, some of its data rows: "" for
// none, or one that an Excel table says is its totals row.
func LeftOut(wb *grid.Workbook, s *grid.Sheet, r grid.Range) string {
	for _, reg := range Regions(wb, s) {
		if reg.TotalRow > 0 && reg.TotalRow == r.R2+1 && reg.Range.C1 <= r.C1 && r.C2 <= reg.Range.C2 && !excelTotals(s, reg.Range) {
			return TotalNamed(s, reg.TotalRow, reg.Range)
		}
	}
	return ""
}
