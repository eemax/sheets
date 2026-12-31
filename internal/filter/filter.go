// Package filter knows Excel's filters: what a file holds of one, which rows
// it shows, and how to say it in words. What Excel does is recorded in
// internal/cli/testdata/excel-edits (filter-*), and held there; a condition
// Excel was not asked about is refused, not guessed.
package filter

import (
	"encoding/xml"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// Filter is a sheet's filter, or a table's.
type Filter struct {
	Ref     grid.Range // with the header row
	Columns []Column   // those something is chosen in, by ID
}

// Column is what is chosen in one column: values ticked in its list, or one or
// two tests, or a top, or an average, or the dates of a month of any year.
type Column struct {
	ID      int // counted from the filter's first, 0 on
	Values  []string
	Blank   bool
	Dates   []Dates
	Tests   []Test
	And     bool // both tests, not either
	Top     *Top
	Dynamic *Dynamic
	// Other is a choice sheets does not judge: "a cell colour".
	Other string

	attrs string // the element's own but colId: a button hidden
	raw   string // as the file has it, until it is changed
}

// Test compares a cell with a value: Op is one of = <> < <= > >=.
type Test struct{ Op, Val string }

// Top is the most (or least) of the numbers, by count or in percent.
type Top struct {
	N       float64
	Percent bool
	Bottom  bool
	At      float64 // the last number that is in
}

// Dynamic is a choice Excel works out: aboveAverage, M1, Q1, today, …
type Dynamic struct {
	Type string
	Val  string // the average, when it was applied
}

// Dates are a year, a month, a day, … chosen in the list.
type Dates struct {
	Unit  string // year, month, day, hour, minute, second
	Parts [6]int // year, month, day, hour, minute, second, as far as Unit
}

var units = []string{"year", "month", "day", "hour", "minute", "second"}

// Active tells whether anything is chosen in the column.
func (c *Column) Active() bool {
	return len(c.Values) > 0 || c.Blank || len(c.Dates) > 0 || len(c.Tests) > 0 || c.Top != nil || c.Dynamic != nil || c.Other != ""
}

// Button tells whether something is chosen in a column, and whether it shows its
// button.
func (f *Filter) Button(id int) (chosen, shown bool) {
	for _, c := range f.Columns {
		if c.ID == id {
			return c.Active(), !strings.Contains(c.attrs, `showButton="0"`) && !strings.Contains(c.attrs, `hiddenButton="1"`)
		}
	}
	return false, true
}

// HideButton leaves the column without a button, its choice as it is.
func (c *Column) HideButton() { c.attrs = ` showButton="0"` }

// Active tells whether anything is chosen in the filter.
func (f *Filter) Active() bool {
	return f != nil && slices.ContainsFunc(f.Columns, func(c Column) bool { return c.Active() })
}

type node struct {
	XMLName xml.Name
	Attrs   []xml.Attr `xml:",any,attr"`
	Kids    []node     `xml:",any"`
	Inner   string     `xml:",innerxml"`
}

func (n *node) attr(name string) string {
	for _, a := range n.Attrs {
		if a.Name.Local == name && a.Name.Space == "" {
			return a.Value
		}
	}
	return ""
}

func truthy(s string) bool { return s == "1" || s == "true" }

// Parse reads an <autoFilter> element.
func Parse(data string) (*Filter, error) {
	var root node
	d := xml.NewDecoder(strings.NewReader(data))
	d.Strict = false // a part of a file: what its prefixes stand for is declared elsewhere
	if err := d.Decode(&root); err != nil {
		return nil, err
	}
	r, err := grid.ParseRange(strings.ReplaceAll(root.attr("ref"), "$", ""))
	if err != nil {
		return nil, err
	}
	f := &Filter{Ref: r}
	for _, n := range root.Kids {
		if n.XMLName.Local != "filterColumn" {
			continue
		}
		c := Column{}
		c.ID, _ = strconv.Atoi(n.attr("colId"))
		for _, a := range n.Attrs {
			if a.Name.Space == "" && a.Name.Local != "xmlns" && a.Name.Local != "colId" {
				c.attrs += fmt.Sprintf(` %s="%s"`, a.Name.Local, escape(a.Value))
			}
		}
		c.raw = n.Inner
		c.read(n.Kids)
		f.Columns = append(f.Columns, c)
	}
	return f, nil
}

func (c *Column) read(kids []node) {
	for _, n := range kids {
		switch n.XMLName.Local {
		case "extLst", "ext", "filterColumn": // Excel for Mac keeps dates chosen by a script in here
			c.read(n.Kids)
		case "filters":
			c.Blank = c.Blank || truthy(n.attr("blank"))
			for _, k := range n.Kids {
				switch {
				case k.XMLName.Local == "dateGroupItem":
					g := Dates{Unit: k.attr("dateTimeGrouping")}
					for i, u := range units {
						g.Parts[i], _ = strconv.Atoi(k.attr(u))
					}
					c.Dates = append(c.Dates, g)
				case truthy(k.attr("blank")):
					c.Blank = true
				default:
					c.Values = append(c.Values, grid.UnescapedText(k.attr("val")))
				}
			}
		case "customFilters":
			c.And = truthy(n.attr("and"))
			for _, k := range n.Kids {
				op := map[string]string{"": "=", "equal": "=", "notEqual": "<>", "lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">", "greaterThanOrEqual": ">="}[k.attr("operator")]
				c.Tests = append(c.Tests, Test{op, grid.UnescapedText(k.attr("val"))})
			}
		case "top10":
			t := &Top{Percent: truthy(n.attr("percent")), Bottom: n.attr("top") != "" && !truthy(n.attr("top"))}
			t.N, _ = strconv.ParseFloat(n.attr("val"), 64)
			t.At, _ = strconv.ParseFloat(n.attr("filterVal"), 64)
			c.Top = t
		case "dynamicFilter":
			c.Dynamic = &Dynamic{Type: n.attr("type"), Val: n.attr("val")}
		case "colorFilter":
			c.Other = "a cell colour"
			if v := n.attr("cellColor"); v != "" && !truthy(v) {
				c.Other = "a font colour"
			}
		case "iconFilter":
			c.Other = "an icon"
		}
	}
}

func escape(s string) string {
	var b strings.Builder
	xml.EscapeText(&b, []byte(s))
	return b.String()
}

func number(v float64) string {
	s := strconv.FormatFloat(v, 'G', -1, 64)
	if a := math.Abs(v); a == 0 || a >= 1e-5 && a < 1e20 {
		s = strconv.FormatFloat(v, 'f', -1, 64)
	}
	return s
}

// XML writes the filter's columns, as an <autoFilter> element holds them. A
// column not changed since it was read is as it was.
func (f *Filter) XML() string {
	var b strings.Builder
	cols := slices.Clone(f.Columns)
	slices.SortStableFunc(cols, func(a, b Column) int { return a.ID - b.ID })
	for _, c := range cols {
		if !c.Active() && c.attrs == "" {
			continue
		}
		fmt.Fprintf(&b, `<filterColumn colId="%d"%s>%s</filterColumn>`, c.ID, c.attrs, c.inner())
	}
	return b.String()
}

func (c *Column) inner() string {
	var b strings.Builder
	switch {
	case c.raw != "":
		return c.raw
	case c.Top != nil:
		b.WriteString("<top10")
		if c.Top.Bottom {
			b.WriteString(` top="0"`)
		}
		if c.Top.Percent {
			b.WriteString(` percent="1"`)
		}
		fmt.Fprintf(&b, ` val="%s" filterVal="%s"/>`, number(c.Top.N), number(c.Top.At))
	case c.Dynamic != nil:
		fmt.Fprintf(&b, `<dynamicFilter type="%s"`, c.Dynamic.Type)
		if c.Dynamic.Val != "" {
			fmt.Fprintf(&b, ` val="%s"`, c.Dynamic.Val)
		}
		b.WriteString("/>")
	case len(c.Tests) > 0:
		b.WriteString("<customFilters")
		if c.And {
			b.WriteString(` and="1"`)
		}
		b.WriteString(">")
		for _, t := range c.Tests {
			b.WriteString("<customFilter")
			if op := map[string]string{"<>": "notEqual", "<": "lessThan", "<=": "lessThanOrEqual", ">": "greaterThan", ">=": "greaterThanOrEqual"}[t.Op]; op != "" {
				fmt.Fprintf(&b, ` operator="%s"`, op)
			}
			fmt.Fprintf(&b, ` val="%s"/>`, escape(grid.EscapedText(t.Val)))
		}
		b.WriteString("</customFilters>")
	case c.Active():
		b.WriteString("<filters")
		if c.Blank {
			b.WriteString(` blank="1"`)
		}
		if len(c.Values) == 0 && len(c.Dates) == 0 {
			b.WriteString("/>")
			break
		}
		b.WriteString(">")
		for _, v := range c.Values {
			fmt.Fprintf(&b, `<filter val="%s"/>`, escape(grid.EscapedText(v)))
		}
		for _, d := range c.Dates {
			b.WriteString("<dateGroupItem")
			for i, u := range units {
				fmt.Fprintf(&b, ` %s="%d"`, u, d.Parts[i])
				if u == d.Unit {
					break
				}
			}
			fmt.Fprintf(&b, ` dateTimeGrouping="%s"/>`, d.Unit)
		}
		b.WriteString("</filters>")
	}
	return b.String()
}

// Set puts a column's choice in place of what it had; one that is not Active
// clears it. A button the file hides stays hidden.
func (f *Filter) Set(c Column) {
	for i, was := range f.Columns {
		if was.ID == c.ID {
			c.attrs = was.attrs
			f.Columns[i] = c
			return
		}
	}
	f.Columns = append(f.Columns, c)
	slices.SortStableFunc(f.Columns, func(a, b Column) int { return a.ID - b.ID })
}

// Cell is a cell as a filter sees it.
type Cell struct {
	Kind  grid.Kind
	Num   float64
	Text  string
	Shown string // what the cell shows
	Dated bool   // its format shows a day, a month or a year
	Timed bool   // it shows a time of day alone, which counts as a day in January 1900
	When  time.Time
}

// trimmed is a text as a filter compares it: no spaces around it.
func trimmed(s string) string { return strings.Trim(s, " ") }

// same tells whether Excel's list takes two texts for one: case does not count,
// nor which sort of space it is, and ß is ss.
func same(a, b string) bool {
	a, b = strings.ReplaceAll(trimmed(a), "\u00a0", " "), strings.ReplaceAll(trimmed(b), "\u00a0", " ")
	if engine.SameText(a, b) {
		return true
	}
	if !strings.ContainsFunc(a+b, func(r rune) bool { return r > 127 }) {
		return false
	}
	n, sure := engine.CompareTexts(a, b)
	return n == 0 && sure
}

func (c Cell) blank() bool { return trimmed(c.Shown) == "" && c.Kind != grid.Bool }

// Unjudged is a condition sheets cannot judge as Excel would.
type Unjudged struct{ why string }

func (u *Unjudged) Error() string { return u.why }

func unjudged(format string, args ...any) error { return &Unjudged{fmt.Sprintf(format, args...)} }

// Shows tells which of a column's cells its choice shows, and works out anew
// what the choice depends on (the last of the top ten, the average).
func (c *Column) Shows(cells []Cell) ([]bool, error) {
	out := make([]bool, len(cells))
	switch {
	case c.Other != "":
		return nil, unjudged("it is filtered by %s, which sheets does not judge", c.Other)
	case c.Top != nil:
		return out, c.top(cells, out)
	case c.Dynamic != nil:
		return out, c.dynamic(cells, out)
	case len(c.Tests) > 0:
		return out, inParts(len(cells), func(from, to int) error {
			for i := from; i < to; i++ {
				for k, t := range c.Tests {
					ok, err := t.meets(cells[i])
					if err != nil {
						return err
					}
					if k == 0 {
						out[i] = ok
					} else if c.And {
						out[i] = out[i] && ok
					} else {
						out[i] = out[i] || ok
					}
				}
			}
			return nil
		})
	case !c.Active():
		for i := range out {
			out[i] = true
		}
		return out, nil
	}
	var in textIndex // those of the list; no cell is read with a space before it
	for i, v := range c.Values {
		if !strings.HasPrefix(v, " ") {
			in.add(v, i)
		}
	}
	var dates dateIndex
	for _, d := range c.Dates {
		dates.add(d)
	}
	return out, inParts(len(cells), func(from, to int) error {
		for i, cell := range cells[from:to] {
			if cell.blank() {
				out[from+i] = c.Blank
				continue
			}
			out[from+i] = in.has(cell.Shown) ||
				cell.Dated && dates.has(cell.When)
		}
		return nil
	})
}

func (d Dates) has(t time.Time) bool {
	at := [6]int{t.Year(), int(t.Month()), t.Day(), t.Hour(), t.Minute(), t.Second()}
	for i, u := range units {
		if at[i] != d.Parts[i] {
			return false
		}
		if u == d.Unit {
			break
		}
	}
	return true
}

func isWild(s string) bool { return strings.ContainsAny(s, "*?") }

// meets judges one test, as Excel does: a number is compared with numbers
// alone and a text with texts alone; what differs from a value (<>) is all that
// is not it, blank cells and other kinds too.
func (t Test) meets(c Cell) (bool, error) {
	if t.Op == "<>" && trimmed(t.Val) == "" {
		return !c.blank(), nil
	}
	num, err := strconv.ParseFloat(t.Val, 64)
	isNum := err == nil
	val := trimmed(t.Val)
	flag, isError := strings.EqualFold(val, "TRUE") || strings.EqualFold(val, "FALSE"), strings.HasPrefix(val, "#")
	switch t.Op {
	case "=", "<>":
		var is bool
		switch {
		case isWild(t.Val):
			is = c.Kind == grid.Text && !c.blank() && engine.MatchWild(t.Val, trimmed(c.Text))
		case t.Op == "=":
			// A space before it is part of it, and no cell is read with one.
			is = !c.blank() && !strings.HasPrefix(t.Val, " ") && same(val, c.Shown)
		case isNum:
			is = c.Kind == grid.Number && Same(c.Num, num)
		case flag, isError:
			is = (c.Kind == grid.Bool || c.Kind == grid.Error) && strings.EqualFold(val, c.Shown)
		default:
			is = c.Kind == grid.Text && engine.MatchWild(t.Val, trimmed(c.Text))
		}
		return is == (t.Op == "="), nil
	}
	n := 0
	switch {
	case isNum:
		if c.Kind != grid.Number {
			return false, nil
		}
		if !Same(c.Num, num) {
			n = 1
			if c.Num < num {
				n = -1
			}
		}
	case flag || isError || isWild(t.Val):
		return false, unjudged("%s %s compares with no number, date or plain text, and what Excel makes of it is not known", t.Op, t.Val)
	default:
		if c.Kind != grid.Text || c.blank() {
			return false, nil
		}
		sure := false
		if n, sure = engine.CompareTexts(trimmed(c.Text), val); !sure {
			if engine.OrderVariesByLanguage(trimmed(c.Text), val) {
				return false, unjudged("the order of %q and %q depends on Excel's language setting", trimmed(c.Text), val)
			}
			return false, unjudged("Excel for Windows and for Mac order %q and %q apart", trimmed(c.Text), val)
		}
	}
	return map[string]bool{"<": n < 0, "<=": n <= 0, ">": n > 0, ">=": n >= 0}[t.Op], nil
}

// Same tells whether two numbers are one to Excel: alike in 15 digits.
func Same(a, b float64) bool {
	if a == b || math.Abs(a-b) > 1e-13*math.Abs(a) { // more than one in the 15th digit
		return a == b
	}
	return digits(a) == digits(b)
}

// numbers are the cells' numbers; Excel takes no top and no average of cells
// with an error among them, nor of none.
func numbers(cells []Cell, what string) ([]float64, error) {
	var out []float64
	for _, c := range cells {
		switch c.Kind {
		case grid.Error:
			return nil, unjudged("%s is not to be had: one of its cells shows %s, and Excel refuses it then too", what, c.Shown)
		case grid.Number:
			out = append(out, c.Num)
		}
	}
	if len(out) == 0 {
		return nil, unjudged("%s is not to be had: the column holds no numbers, and Excel refuses it then too", what)
	}
	return out, nil
}

func (c *Column) top(cells []Cell, out []bool) error {
	t := *c.Top
	nums, err := numbers(cells, map[bool]string{false: "a top", true: "a bottom"}[t.Bottom])
	if err != nil {
		return err
	}
	slices.Sort(nums)
	n := int(t.N)
	if t.Percent {
		n = int(math.Floor(float64(len(nums)) * t.N / 100))
	}
	n = min(max(n, 1), len(nums))
	t.At = nums[len(nums)-n]
	if t.Bottom {
		t.At = nums[n-1]
	}
	if t.At != c.Top.At {
		c.raw = ""
	}
	c.Top = &t
	for i, cell := range cells {
		out[i] = cell.Kind == grid.Number && (t.Bottom && cell.Num <= t.At || !t.Bottom && cell.Num >= t.At)
	}
	return nil
}

func (c *Column) dynamic(cells []Cell, out []bool) error {
	d := *c.Dynamic
	months := func(from, to int) {
		for i, cell := range cells {
			out[i] = (cell.Dated || cell.Timed) && int(cell.When.Month()) >= from && int(cell.When.Month()) <= to
		}
	}
	switch {
	case d.Type == "aboveAverage" || d.Type == "belowAverage":
		nums, err := numbers(cells, "an average")
		if err != nil {
			return err
		}
		sum := 0.0
		for _, n := range nums {
			sum += n
		}
		avg := sum / float64(len(nums))
		if v := excelNumber(avg); v != d.Val {
			d.Val, c.raw = v, ""
		}
		c.Dynamic = &d
		// To 15 digits, as Excel does: six times 0.1 comes to 0.09999999999999999 on
		// average, and none of the six is above it.
		mean := fifteen(avg)
		for i, cell := range cells {
			out[i] = cell.Kind == grid.Number && (d.Type == "aboveAverage" && fifteen(cell.Num) > mean || d.Type == "belowAverage" && fifteen(cell.Num) < mean)
		}
		return nil
	case len(d.Type) > 1 && d.Type[0] == 'M':
		if m, err := strconv.Atoi(d.Type[1:]); err == nil && m >= 1 && m <= 12 {
			months(m, m)
			return nil
		}
	case len(d.Type) == 2 && d.Type[0] == 'Q' && d.Type[1] >= '1' && d.Type[1] <= '4':
		q := int(d.Type[1] - '0')
		months(3*q-2, 3*q)
		return nil
	}
	return unjudged("%q counts from the day Excel applies it, which sheets cannot", d.Words())
}

// excelNumber writes a number as Excel does in a file: in 15 digits, or in 17
// where those are not the very number.
func excelNumber(v float64) string {
	s := strconv.FormatFloat(v, 'G', 15, 64)
	if back, err := strconv.ParseFloat(s, 64); err != nil || back != v {
		s = strconv.FormatFloat(v, 'G', 17, 64)
	}
	return s
}

// fifteen is a number to the 15 digits Excel compares by.
func fifteen(v float64) float64 {
	r, err := strconv.ParseFloat(strconv.FormatFloat(v, 'e', 14, 64), 64)
	if err != nil {
		return v
	}
	return r
}
