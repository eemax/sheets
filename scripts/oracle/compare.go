package main

import (
	"fmt"
	"io"
	"regexp"
	"slices"
	"sort"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// answers are Excel's values of a workbook, wherever they come from.
type answers interface {
	at(sheet string, row, col int) (excel.Value, bool)
	size(sheet string) [2]int
}

// webAnswers are Excel for the web's.
type webAnswers struct{ *excel.Reply }

func (w webAnswers) at(sheet string, row, col int) (excel.Value, bool) {
	s := w.Sheet(sheet)
	if s == nil {
		return excel.Value{}, false
	}
	return s.At(row, col), true
}

func (w webAnswers) size(sheet string) [2]int {
	if s := w.Sheet(sheet); s != nil {
		return s.Size()
	}
	return [2]int{}
}

// savedAnswers are those in a file desktop Excel saved.
type savedAnswers struct{ *excel.Book }

func (b savedAnswers) at(sheet string, row, col int) (excel.Value, bool) {
	s := b.Sheet(sheet)
	if s == nil {
		return excel.Value{}, false
	}
	if c := s.Cells[[2]int{row, col}]; c != nil {
		return c.V, true
	}
	return excel.Value{}, true
}

func (b savedAnswers) size(sheet string) (n [2]int) {
	if s := b.Sheet(sheet); s != nil {
		for at := range s.Cells {
			n[0], n[1] = max(n[0], at[0]), max(n[1], at[1])
		}
	}
	return n
}

// Outcome is how sheets compares with Excel on one formula.
type Outcome struct {
	Sheet   string   `json:"sheet"`
	Cell    string   `json:"cell"`
	Formula string   `json:"formula"`
	Kind    string   `json:"kind"` // agree, close, unknown, differ, clock, unprefixed
	Excel   string   `json:"excel,omitempty"`
	Sheets  string   `json:"sheets,omitempty"`
	Why     string   `json:"why,omitempty"`    // unknown: sheets' reason
	Own     string   `json:"own,omitempty"`    // differ: "own", "follows" (another formula's difference), or why that could not be told
	Stored  string   `json:"stored,omitempty"` // the result the file holds, when it is not Excel's
	Fns     []string `json:"functions,omitempty"`
}

// Comparison is a workbook's.
type Comparison struct {
	Formulas int            `json:"formulas"`
	Counts   map[string]int `json:"counts"`
	All      []Outcome      `json:"-"`
	Notable  []Outcome      `json:"notable,omitempty"` // all but those that agree
	FixError string         `json:"fix_error,omitempty"`
}

// clock are functions whose value changes from one moment, or one machine,
// to the next.
var clock = regexp.MustCompile(`(?i)\b(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY|INFO|CELL)\(`)

// compare holds sheets to Excel's answers, formula by formula, twice: with
// the file's results taken out, so that sheets computes all of them as check
// --fix would store them; and, for a difference, with Excel's answer in
// every other formula, so that one a formula takes over from the cells it
// reads is told from its own.
func compare(data []byte, ans answers) (*Comparison, error) {
	book, err := excel.ReadBook(data)
	if err != nil {
		return nil, err
	}
	for _, s := range book.Sheets {
		s.Extra = ans.size(s.Name)
	}
	bare, err := book.Strip()
	if err != nil {
		return nil, err
	}
	opts := xlsx.CheckOptions{Budget: 5 * time.Minute, Compare: 5 * time.Minute}
	res, err := checkResults(bare, opts)
	if err != nil {
		return nil, err
	}
	c := &Comparison{Counts: map[string]int{}, FixError: res.FixError}
	why := map[string]string{}
	for _, u := range res.Unknown {
		why[key(u.Sheet, u.Row, u.Col)] = u.Why
	}
	prefixed := map[string]bool{}
	byKey := map[string]int{}
	type anchor struct {
		rg grid.Range
		n  int
	}
	for _, s := range res.Before.Sheets {
		s.Each(s.Used(), func(r, col int, cell *grid.Cell) {
			if cell.Formula != "" && cell.Unprefixed {
				prefixed[key(s.Name, r, col)] = true
			}
		})
	}
	for _, s := range res.After.Sheets {
		var arrays []anchor
		s.Each(s.Used(), func(r, col int, cell *grid.Cell) {
			if cell.Formula == "" {
				return
			}
			k := key(s.Name, r, col)
			want, ok := ans.at(s.Name, r, col)
			if !ok {
				return
			}
			o := Outcome{Sheet: s.Name, Cell: grid.CellName(r, col), Formula: cell.Formula, Excel: want.String(), Fns: formula.CalledFunctions(cell.Formula)}
			got := fromGrid(*cell)
			_, unknown := why[k]
			switch {
			case prefixed[k]:
				o.Kind, o.Why = "unprefixed", "stored without the _xlfn. prefix: Excel shows "+want.String()
			case clock.MatchString(cell.Formula):
				o.Kind = "clock"
			case unknown || cell.Pending || cell.Kind == grid.Empty:
				o.Kind, o.Why = "unknown", why[k]
			default:
				o.Sheets = got.String()
				o.Kind = kindOf(excel.Compare(want, got))
			}
			if src := book.Sheet(s.Name); src != nil && o.Kind != "clock" {
				if in := src.Cells[[2]int{r, col}]; in != nil && in.V.Kind != excel.Blank && excel.Compare(want, in.V) == excel.Differs {
					o.Stored = in.V.String()
					c.Counts["stored"]++
				}
			}
			byKey[k] = len(c.All)
			for _, a := range s.Arrays {
				if a.R1 == r && a.C1 == col {
					arrays = append(arrays, anchor{a, len(c.All)})
				}
			}
			c.All = append(c.All, o)
		})
		// The cells spills fill, and cells one of the two fills alone.
		src := book.Sheet(s.Name)
		if src == nil {
			continue
		}
		size := ans.size(s.Name)
		used := s.Used()
		for r := 1; r <= max(size[0], used.R2); r++ {
			for col := 1; col <= max(size[1], used.C2); col++ {
				in := src.Cells[[2]int{r, col}]
				if in != nil && (in.Formula != "" || in.Kind != excel.Constant || in.V.Kind != excel.Blank && !src.Filled(r, col)) {
					continue
				}
				want, _ := ans.at(s.Name, r, col)
				got := fromGrid(s.Get(r, col))
				if want.Kind == excel.Blank && got.Kind == excel.Blank || excel.Compare(want, got) != excel.Differs {
					continue
				}
				n := -1
				for _, a := range arrays {
					if a.rg.Contains(r, col) {
						n = a.n
					}
				}
				for back := r; n < 0 && back > 0; back-- { // Excel spills, sheets does not
					for left := col; n < 0 && left > 0; left-- {
						if x, ok := byKey[key(s.Name, back, left)]; ok {
							n = x
						}
					}
				}
				if n < 0 || c.All[n].Kind != "agree" && c.All[n].Kind != "close" {
					continue
				}
				o := &c.All[n]
				o.Kind = "differ"
				o.Excel += fmt.Sprintf(" (in its spill, %s: %s)", grid.CellName(r, col), want)
				o.Sheets += fmt.Sprintf(" (%s: %s)", grid.CellName(r, col), got)
			}
		}
	}
	c.Formulas = len(c.All)
	differs := false
	for _, o := range c.All {
		c.Counts[o.Kind]++
		differs = differs || o.Kind == "differ"
	}
	if differs {
		if err := c.separate(book, ans, opts); err != nil {
			return nil, err
		}
	}
	for _, o := range c.All {
		if o.Kind != "agree" && o.Kind != "clock" || o.Stored != "" {
			c.Notable = append(c.Notable, o)
		}
	}
	return c, nil
}

// separate tells each difference a formula makes itself from one it takes
// over from what it reads.
func (c *Comparison) separate(book *excel.Book, ans answers, opts xlsx.CheckOptions) error {
	full, err := book.Inject(ans.at)
	if err != nil {
		return err
	}
	res, err := checkResults(full, opts)
	if err != nil {
		return err
	}
	own := map[string]bool{}
	for _, d := range res.Differ {
		own[key(d.Sheet, d.Row, d.Col)] = true
	}
	for i := range c.All {
		o := &c.All[i]
		if o.Kind != "differ" {
			continue
		}
		r, col, _ := grid.ParseCell(o.Cell)
		switch {
		case own[key(o.Sheet, r, col)] || strings.Contains(o.Excel, "(in its spill"):
			o.Own = "own"
		case formula.DepsOf(o.Formula).Volatile || res.NotCompared > 0:
			o.Own = "not told"
		default:
			o.Own = "follows"
		}
	}
	return nil
}

func kindOf(m excel.Match) string { return [...]string{"differ", "agree", "close"}[m] }

func key(sheet string, row, col int) string {
	return strings.ToLower(sheet) + "!" + grid.CellName(row, col)
}

func fromGrid(c grid.Cell) excel.Value {
	switch c.Kind {
	case grid.Number:
		return excel.Num(c.Num)
	case grid.Text:
		return excel.Str(c.Text)
	case grid.Bool:
		return excel.Boolean(c.Bool)
	case grid.Error:
		return excel.Err(c.Text)
	}
	return excel.Value{}
}

// print writes a comparison in a few lines: the counts, then what differs,
// a formula's own differences first; limit bounds how many (0: all).
func (c *Comparison) print(w io.Writer, name string, limit int) {
	parts := []string{fmt.Sprintf("%d agree", c.Counts["agree"]+c.Counts["close"])}
	if n := c.Counts["close"]; n > 0 {
		parts[0] += fmt.Sprintf(", of them %d close", n)
	}
	add := func(kind, says string) {
		if n := c.Counts[kind]; n > 0 {
			parts = append(parts, fmt.Sprintf("%d %s", n, says))
		}
	}
	parts = append(parts, fmt.Sprintf("%d unknown to sheets", c.Counts["unknown"]), fmt.Sprintf("%d differ", c.Counts["differ"]))
	add("unprefixed", "without the prefix Excel needs")
	add("clock", "change with the clock (not compared)")
	fmt.Fprintf(w, "%s: %d formulas: %s\n", name, c.Formulas, strings.Join(parts, ", "))
	if n := c.Counts["stored"]; n > 0 {
		fmt.Fprintf(w, "  %d results the file holds are not Excel's:", n)
		shown := 0
		for _, o := range c.All {
			if o.Stored == "" {
				continue
			}
			if shown++; limit > 0 && shown > 5 {
				fmt.Fprint(w, " …")
				break
			}
			fmt.Fprintf(w, " %s!%s holds %s, Excel gives %s;", o.Sheet, o.Cell, clip(o.Stored, 40), clip(o.Excel, 40))
		}
		fmt.Fprintln(w)
	}
	if c.FixError != "" {
		fmt.Fprintf(w, "  sheets could not work the file out: %s\n", c.FixError)
	}
	var list []Outcome
	for _, o := range c.All {
		if o.Kind == "differ" || o.Kind == "unprefixed" {
			list = append(list, o)
		}
	}
	sort.SliceStable(list, func(i, j int) bool { return rank(list[i]) < rank(list[j]) })
	for i, o := range list {
		if limit > 0 && i == limit {
			fmt.Fprintf(w, "  … and %d more (--all)\n", len(list)-i)
			break
		}
		at := o.Sheet + "!" + o.Cell
		if o.Kind == "unprefixed" {
			fmt.Fprintf(w, "  %s  =%s  %s\n", at, clip(o.Formula, 70), o.Why)
			continue
		}
		note := ""
		if o.Own != "own" {
			note = map[string]string{"follows": "  (follows a cell it reads)", "not told": "  (its own or a cell's it reads: not told)"}[o.Own]
		}
		fmt.Fprintf(w, "  %s  =%s  Excel %s  sheets %s%s\n", at, clip(o.Formula, 70), clip(o.Excel, 60), clip(o.Sheets, 60), note)
	}
	if n := c.Counts["unknown"]; n > 0 {
		by := map[string]int{}
		for _, o := range c.All {
			if o.Kind == "unknown" {
				by[clip(o.Why, 100)]++
			}
		}
		why := make([]string, 0, len(by))
		for k := range by {
			why = append(why, k)
		}
		slices.SortFunc(why, func(a, b string) int {
			if by[a] != by[b] {
				return by[b] - by[a]
			}
			return strings.Compare(a, b)
		})
		for i, k := range why {
			if limit > 0 && i == 5 {
				fmt.Fprintf(w, "  … and %d more reasons\n", len(why)-i)
				break
			}
			fmt.Fprintf(w, "  unknown ×%d: %s\n", by[k], k)
		}
	}
}

func rank(o Outcome) int {
	switch {
	case o.Own == "own":
		return 0
	case o.Kind == "unprefixed":
		return 1
	}
	return 2
}

func clip(s string, n int) string {
	if r := []rune(s); len(r) > n {
		return string(r[:n-1]) + "…"
	}
	return s
}

// crashed is sheets failing on a workbook.
type crashed struct{ what string }

func (c *crashed) Error() string { return "sheets crashes: " + c.what }

func checkResults(data []byte, opts xlsx.CheckOptions) (res *xlsx.CheckResult, err error) {
	defer func() {
		if r := recover(); r != nil {
			res, err = nil, &crashed{fmt.Sprint(r)}
		}
	}()
	return xlsx.CheckResults("book.xlsx", data, opts)
}
