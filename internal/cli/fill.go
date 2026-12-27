package cli

import (
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/series"
	"github.com/spf13/cobra"
)

type fillReport struct {
	File string `json:"file"`
	book.FillResult
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

func (a *app) fillCmd() *cobra.Command {
	var step, end string
	var count int
	var right bool
	cmd := &cobra.Command{
		Use:   "fill <file> <range> [start [next]]",
		Short: "Continue a series, as Excel's fill handle: months, dates, numbers, formulas",
		Long: `Fill cells with the series their first ones begin, as dragging Excel's fill
handle does: 1, 2 gives 3; Jan gives Feb; Mon, Tue; Q4 is followed by Q1,
"Week 1" by "Week 2", a date by the next day, two dates a month apart by the
next month (month ends stay month ends). Formulas shift. Every cell looks as
the one it goes on from.

  sheets fill book.xlsx Plan!A2:A13               go on from the cells filled
  sheets fill book.xlsx Plan!A2:A13 Jan           write the first, and go on
  sheets fill book.xlsx Plan!A2 2026-01-31 --step month --count 12
  sheets fill book.xlsx Plan!B1:M1 Jan            to the right
  sheets fill book.xlsx Plan!A2:D3 --count 24     each column from its two cells

<range> is all the cells of the series, or with --count or --until only the
ones it starts from. --count counts those in. --until stops at the last value
not past the one given. --step is a number, or for dates day, weekday, week,
month, quarter or year ("3 months"). One number without --step is only copied,
as in Excel, and so is a text without a number in it.

A range of one row is filled to the right, others down; with --count or
--until, down unless --right. An Excel table filled past its end grows.

With a start value:
` + newSheetHelp,
		Args: cobra.RangeArgs(2, 4),
		RunE: func(cmd *cobra.Command, args []string) error {
			starts := args[2:]
			ed, err := book.Edit(args[0], len(starts) > 0)
			if err != nil {
				return err
			}
			defer ed.Close()
			var sheet string
			var rg *grid.Range
			if len(starts) > 0 && !strings.Contains(args[1], "[") {
				sheet, _, rg, err = sheetFor(ed, args[0], args[1])
			} else {
				if sheet, rg, err = analyze.Resolve(ed.Workbook(), args[1]); err == nil {
					a.leftOut(ed.Workbook(), sheet, args[1], rg)
				}
			}
			if err != nil {
				return err
			}
			if rg == nil || rg.OpenDown() || rg.OpenRight() {
				return fmt.Errorf("%q: give the cells to fill, like Plan!A2:A13", args[1])
			}
			r := *rg
			o := book.FillOptions{Count: count, Right: right}
			if step != "" {
				if o.Step, err = series.ParseStep(step); err != nil {
					return err
				}
			}
			ends := cmd.Flags().Changed("until")
			if ends {
				v := input.Parse(end, false)
				o.Until = &v
			}
			counted := cmd.Flags().Changed("count")
			switch {
			case counted && ends:
				return errors.New("--count and --until both say where the series ends; give one")
			case counted && count < 1:
				return fmt.Errorf("--count %d: how many cells the series has, the first among them", count)
			case ends && end == "":
				return errors.New("--until needs a value")
			}
			whole := !counted && !ends
			if whole && r.Rows() == 1 && r.Cols() > 1 {
				o.Right = true
			}
			long, lines := r.Rows(), r.Cols()
			if o.Right {
				long, lines = lines, long
			}
			start := r
			if len(starts) > 0 {
				if lines > 1 {
					return fmt.Errorf("%s has %d %s, and a start value is of one series: fill them one by one, or write the first cells and fill the range without values", args[1], lines, map[bool]string{true: "rows", false: "columns"}[o.Right])
				}
				if long < len(starts) && long > 1 {
					return fmt.Errorf("%s is smaller than the %d values given", args[1], len(starts))
				}
				if !whole && long > len(starts) {
					return fmt.Errorf("%s is %d cells, and --%s says how long the series is: give the range alone, or its first cell with --%[3]s", args[1], long, map[bool]string{true: "count", false: "until"}[counted])
				}
				start = firstOf(r, len(starts), o.Right)
				values, _ := ed.(book.ValuesOnly)
				if f, ok := ed.(interface{ Fully() error }); ok { // which fills
					if err := f.Fully(); err != nil {
						return err
					}
				}
				for i, text := range starts {
					v := input.Parse(text, false)
					if v.Formula != "" && values != nil && values.HoldsValues() {
						return fmt.Errorf("%s is a CSV file, which holds values: sheets set computes a formula for each of its rows", args[0])
					}
					if v.Formula != "" {
						if v.Formula, err = sheetTableRefs(ed.Workbook(), v.Formula); err != nil {
							return err
						}
					}
					row, col := r.R1+i, r.C1
					if o.Right {
						row, col = r.R1, r.C1+i
					}
					if v.Formula != "" && formula.HasRowPlaceholder(v.Formula) {
						v.Formula = formula.FillRow(v.Formula, row)
					}
					if err := ed.Set(sheet, row, col, v); err != nil {
						return err
					}
				}
			} else if whole {
				n, err := begun(ed.Workbook().Sheet(sheet), r, o.Right)
				if err != nil {
					return fmt.Errorf("%s: %w", grid.FormatRef(sheet, r), err)
				}
				start = firstOf(r, n, o.Right)
			}
			if whole {
				o.Count = long
			}
			res, err := ed.Fill(sheet, start, o)
			if err != nil {
				return err
			}
			a.tookSeries(sheet, start, res)
			if err := ed.Save(a.dryRun); err != nil {
				return err
			}
			a.track(args[0], ed)
			out := fillReport{args[0], res, ed.Warnings(), a.dryRun}
			if a.json {
				return a.printJSON(out)
			}
			a.printDryRun()
			a.say(false, "filled %s from %s\n", res.To, start)
			for i, l := range res.Lines {
				if i == 8 {
					a.printf("  and %d more\n", len(res.Lines)-i)
					break
				}
				a.printf("  %s\n", fillLine(l))
			}
			for _, n := range res.Notes {
				a.printf("note: %s\n", n)
			}
			a.printWarnings(out.Warnings)
			return nil
		},
	}
	f := cmd.Flags()
	f.IntVar(&count, "count", 0, "how many cells the series has, the ones it starts from among them")
	f.StringVar(&end, "until", "", "the value to stop at, or before")
	f.StringVar(&step, "step", "", "from one cell to the next: 5, -1, or for dates day, weekday, week, month, quarter, year")
	f.BoolVar(&right, "right", false, "fill to the right, not down")
	return cmd
}

// firstOf is the first n cells of r along the way it is filled.
func firstOf(r grid.Range, n int, right bool) grid.Range {
	if right {
		r.C2 = r.C1 + n - 1
	} else {
		r.R2 = r.R1 + n - 1
	}
	return r
}

// begun counts the cells a range's series start from: those filled before its
// first empty one, alike in every line.
func begun(s *grid.Sheet, r grid.Range, right bool) (int, error) {
	long, lines := r.Rows(), r.Cols()
	if right {
		long, lines = lines, long
	}
	n, first := -1, ""
	for k := range lines {
		have := 0
		name := grid.ColName(r.C1 + k)
		if right {
			name = fmt.Sprintf("row %d", r.R1+k)
		}
		for i := range long {
			row, col := r.R1+i, r.C1+k
			if right {
				row, col = r.R1+k, r.C1+i
			}
			if c := s.At(row, col); c == nil || c.IsEmpty() {
				break
			}
			have++
		}
		if n >= 0 && have != n {
			return 0, fmt.Errorf("%s has %s to start from and %s %d; fill them apart, or give the cells to start from alone, with --count", first, plural(n, "cell"), name, have)
		}
		n, first = have, name
	}
	if n == 0 {
		return 0, errors.New("the first cell is empty, and a series starts from a value: give it after the range (… Jan), or write it first")
	}
	return n, nil
}

func fillLine(l book.FillLine) string {
	if len(l.Shown) == 0 {
		return l.At + ": the formula, its references shifting"
	}
	shown := make([]string, len(l.Shown))
	for i, s := range l.Shown {
		if r := []rune(s); len(r) > 30 {
			s = string(r[:29]) + "…"
		}
		shown[i] = s
	}
	if last := len(shown) - 1; last >= 3 {
		return fmt.Sprintf("%s: %s … %s", l.At, strings.Join(shown[:last], ", "), shown[last])
	}
	return l.At + ": " + strings.Join(shown, ", ")
}
