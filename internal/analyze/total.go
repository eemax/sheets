package analyze

import (
	"fmt"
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
	// adds is a formula with a function that adds up.
	adds = regexp.MustCompile(`(?i)(SUM|SUBTOTAL|AGGREGATE)[A-Z]*\(`)
)

// IsTotal tells whether a row sums up the rows above it that are given, by its figures: it
// holds sums and no other number, or it is labelled a total and holds a formula over those
// rows, or typed numbers that are their sum. A label that begins with Total makes none of a
// row that holds figures of its own; one that says Total and nothing else does.
func IsTotal(wb *grid.Workbook, s *grid.Sheet, row int, above grid.Range) bool {
	sums, elsewhere, over, other, added := 0, 0, 0, 0, 0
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
			from := takesIn(s, row, col, c.Formula, above)
			u := strings.ToUpper(strings.TrimSpace(c.Formula))
			sum := strings.HasPrefix(u, "SUM(") || strings.HasPrefix(u, "SUBTOTAL(")
			switch {
			case sum && from == otherCells:
				elsewhere++ // the sum of another sheet's: a record of a summary
			case sum:
				sums++
			case c.Kind == grid.Number:
				other++
			}
			if from == rowsAbove {
				over++
			}
		case c.Kind == grid.Number:
			other++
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
	return over > 0 || added > 0 || onlyTotal.MatchString(label) || other+sums+elsewhere == 0
}

// taken is where the cells stand that a formula takes in.
type taken uint8

const (
	untold     taken = iota // by a name, or in no cell
	rowsAbove               // of its own block, or above that
	otherCells              // its own row, or another sheet
)

// takesIn tells whether a formula takes in rows of its block above its own, and not as the one
// above it does: a balance adds to that of the row before, in every row.
func takesIn(s *grid.Sheet, row, col int, f string, above grid.Range) taken {
	if before := s.At(row-1, col); before != nil && before.Formula != "" && formula.Shift(before.Formula, 1, 0) == f {
		return otherCells
	}
	if strings.Contains(f, "[") { // a table's column
		if strings.Contains(f, "[@") || strings.Contains(strings.ToUpper(f), "[#THIS ROW]") {
			return otherCells
		}
		return rowsAbove
	}
	from := untold
	for _, u := range formula.RefUses(f) {
		switch {
		case u.Sheet != "" && !strings.EqualFold(u.Sheet, s.Name):
			if from == untold {
				from = otherCells
			}
		case u.Range.R1 <= row && u.Range.R2 >= row:
			return otherCells // what it is about is its own row
		case !u.Range.Intersect(grid.Range{R1: 1, C1: above.C1, R2: row - 1, C2: above.C2}).Empty():
			from = rowsAbove
		}
	}
	return from
}

// isSum tells whether a typed number is what those of a column add up to, in as many
// decimals as it has.
func isSum(wb *grid.Workbook, s *grid.Sheet, n float64, above grid.Range) bool {
	sum, of := sumOf(wb, s, above)
	return of > 1 && addsUp(n, sum)
}

// sumOf adds up the numbers of a column, and says how many there are: none where one is unknown.
func sumOf(wb *grid.Workbook, s *grid.Sheet, in grid.Range) (sum float64, of int) {
	for r := in.R1; r <= in.R2; r++ {
		switch c := wb.Value(s, r, in.C1); {
		case c == nil:
		case c.Pending:
			return 0, 0
		case c.Kind == grid.Number:
			sum += c.Num
			of++
		}
	}
	return sum, of
}

// addsUp tells whether a number is a sum, rounded to the decimals it has.
func addsUp(n, sum float64) bool {
	decimals := 0
	if _, d, ok := strings.Cut(strconv.FormatFloat(n, 'f', -1, 64), "."); ok {
		decimals = len(d)
	}
	return math.Abs(sum-n) <= max(.5000001*math.Pow(10, -float64(decimals)), math.Abs(n)*1e-12)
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

// SumsUp is what WhyLeftOut says of a row that is a total by its figures.
const SumsUp = " sums up the others, and is left out"

// WhyLeftOut says, after the name of a total row, why it is no record: it sums up the others, or
// its label alone says so. Then its figure is told beside what the rows above add up to, where
// they are known: "though its 99 is not the sum of the rows above (15)"; so is a typed figure
// of a row that sums up others in another column (butFor). blocks are the rows it may sum up:
// those of each block of its table, its own last.
func WhyLeftOut(wb *grid.Workbook, s *grid.Sheet, row int, blocks []grid.Range) string {
	own := blocks[len(blocks)-1]
	for _, t := range s.Tables {
		if t.Totals > 0 && t.Range.R2 == row && t.Range.C1 <= own.C1 && own.C2 <= t.Range.C2 {
			return " is the totals row of its Excel table, and is left out"
		}
	}
	not := ""
	for col := own.C1; col <= own.C2; col++ {
		c := s.At(row, col)
		if c == nil {
			continue
		}
		if adds.MatchString(c.Formula) && takesIn(s, row, col, c.Formula, own) == rowsAbove {
			if len(blocks) > 1 {
				return SumsUp // which of them it takes in is the formula's to say
			}
			return butFor(wb, s, row, col, blocks)
		}
		if c = wb.Value(s, row, col); c.Pending || c.Kind != grid.Number {
			continue
		}
		sum, of := 0.0, 0
		for i := len(blocks) - 1; i >= 0; i-- {
			b := blocks[i]
			part, n := sumOf(wb, s, grid.Range{R1: b.R1, C1: col, R2: min(b.R2, row-1), C2: col})
			if sum, of = sum+part, of+n; n > 0 && addsUp(c.Num, part) {
				return butFor(wb, s, row, col, blocks[i:i+1])
			} else if n > 0 && addsUp(c.Num, sum) {
				return butFor(wb, s, row, col, blocks[i:])
			}
		}
		if f := wb.FormatOf(c); of > 0 && not == "" && !f.Kind.IsTemporal() {
			all := grid.Cell{Kind: grid.Number, Num: sum}
			not = fmt.Sprintf(", though its %s is not the sum of the rows above (%s)", grid.Display(c, f, wb.Date1904), grid.Display(&all, f, wb.Date1904))
		}
	}
	return " is left out for its label" + not
}

// butFor is SumsUp for a row whose figure in the column by is the sum of the rows of blocks, and
// names the first typed number in another column that is not theirs. One within what they hold
// may be their average, or what they have in common, and nothing is said of it; nor of a column
// that holds more than numbers.
func butFor(wb *grid.Workbook, s *grid.Sheet, row, by int, blocks []grid.Range) string {
	own := blocks[len(blocks)-1]
	at, more := "", 0
	for col := own.C1; col <= own.C2; col++ {
		c := s.At(row, col)
		if col == by || c == nil || c.Formula != "" || c.Kind != grid.Number {
			continue
		}
		f := wb.FormatOf(c)
		if f.Kind.IsTemporal() || f.Kind == grid.Percent {
			continue
		}
		sum, least, most, of := 0.0, math.Inf(1), math.Inf(-1), 0
		only := true
		for _, b := range blocks {
			for r := b.R1; r <= min(b.R2, row-1) && only; r++ {
				switch v := wb.Value(s, r, col); {
				case v == nil || v.IsEmpty():
				case v.Pending || v.Kind != grid.Number:
					only = false
				default:
					sum, least, most, of = sum+v.Num, min(least, v.Num), max(most, v.Num), of+1
				}
			}
		}
		if !only || of == 0 || addsUp(c.Num, sum) || c.Num >= least && c.Num <= most {
			continue
		}
		if at != "" {
			more++
			continue
		}
		all := grid.Cell{Kind: grid.Number, Num: sum}
		at = fmt.Sprintf("%s (%s, where the rows above add up to %s)", grid.CellName(row, col), grid.Display(c, f, wb.Date1904), grid.Display(&all, f, wb.Date1904))
	}
	switch {
	case at == "":
		return SumsUp
	case more > 0:
		at += fmt.Sprintf(" and %d more", more)
	}
	return " sums up the others, but for " + at + ", and is left out"
}

// LeftOut describes a total inferred just below r, and gives the block
// to look below for more records. A column that is to be filled can
// itself be empty below the gap. Count records across the whole table.
func LeftOut(wb *grid.Workbook, s *grid.Sheet, r grid.Range, regions []Region) (string, Extent) {
	block := Extent{Range: r}
	var blocks []grid.Range
	for _, reg := range regions {
		if reg.Range.R1 > r.R2+1 {
			break
		}
		if reg.Range.C1 > r.C1 || r.C2 > reg.Range.C2 {
			continue
		}
		if !reg.Body.Empty() {
			blocks = append(blocks, reg.Body)
			if (reg.Body.R2 == r.R2 || reg.Range.R2 == r.R2) && reg.Range.R1 <= r.R1 {
				block = reg.Extent(nil)
			}
		}
		if reg.TotalRow == r.R2+1 && len(blocks) > 0 && !excelTotals(s, reg.Range) {
			return TotalNamed(s, reg.TotalRow, reg.Range) + WhyLeftOut(wb, s, reg.TotalRow, blocks), reg.Extent(nil)
		}
	}
	return "", block
}
