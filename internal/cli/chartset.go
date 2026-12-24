package cli

import (
	"errors"
	"fmt"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type chartSetResult struct {
	File   string     `json:"file"`
	Chart  string     `json:"chart"`
	Was    grid.Chart `json:"was"`
	Now    grid.Chart `json:"now"`
	Notes  []string   `json:"notes,omitempty"`
	DryRun bool       `json:"dry_run,omitempty"`
}

func (a *app) chartSetCmd() *cobra.Command {
	var title, x, from, through, subtitle, focus, against, typ string
	var house bool
	var y, add, drop []string
	cmd := &cobra.Command{
		Use:   "set <file> <Sheet!cell>",
		Short: "Give a chart other data, series or a title, or the house style",
		Long: `Change a chart where it stands: its ranges, its series, its title. Type,
colours, axes, size and place stay as they are, whoever made it. <Sheet!cell>
is the cell its top-left corner is on (sheets chart list shows it).

  sheets chart set book.xlsx Sales!H2 --through 14         # the data now runs to row 14
  sheets chart set book.xlsx Plan!B20 --through N          # or to column N
  sheets chart set book.xlsx Sales!H2 --add D4:D14         # one series more
  sheets chart set book.xlsx Sales!H2 --drop Target        # one less
  sheets chart set book.xlsx Sales!H2 --title 'Sales 2027'
  sheets chart set book.xlsx Sales!H2 --x A4:A14 --y B4:B14,D4:D14

--through and --from give every range that ends, or begins, with the chart's
data another last or first line. --y lists the values of all its series: one
over a column it draws already keeps its look, another takes the place of
one left out, and one more is made like the last, in a colour of its own.
A series' name is read from the cell the others have theirs in, the header.
Ranges without a sheet are on the sheet the chart reads.

  sheets chart set book.xlsx Sales!H2 --focus Norway       # what it is about now
  sheets chart set book.xlsx Old!B2 --house --title 'Norway leads' --focus Norway

--focus, --against, --subtitle and --type are for charts in the house style
(see sheets chart add). --house draws any chart anew in it, over the same
cells and in the same place: the look it had goes. --focus none and
--against none take them away.`,
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			wb, err := chartBook(args[0])
			if err != nil {
				return err
			}
			sheet, cell, err := chartPlace(wb, args[1])
			if err != nil {
				return err
			}
			if cmd.Flags().Changed("title") && strings.TrimSpace(title) == "" {
				return errors.New("--title is empty: give the text the chart is to have")
			}
			ed := xlsx.ChartEdit{Title: title, Subtitle: subtitle, Focus: focus, Against: against, Type: typ, House: house}
			for _, f := range []struct {
				name, v string
				to      *int
			}{{"from", from, &ed.First}, {"through", through, &ed.Last}} {
				if f.v == "" {
					continue
				}
				n, err := strconv.Atoi(f.v)
				cols := false
				if err != nil {
					n, cols = grid.ColIndex(strings.ToUpper(f.v))
					if !cols {
						return fmt.Errorf("--%s %s: give a row (14) or a column (N)", f.name, f.v)
					}
				}
				if n < 1 || !cols && n > grid.MaxRows {
					return fmt.Errorf("--%s %s: no such row", f.name, f.v)
				}
				if from != "" && through != "" && f.name == "through" && cols != ed.Cols {
					return errors.New("--from and --through: give two rows or two columns")
				}
				*f.to, ed.Cols = n, cols
			}
			home := chartHome(wb, sheet, cell)
			ref := func(flag, v string) (string, error) {
				if r, at, byName := chartColumn(wb, sheet, cell, v); r != "" {
					a.tookColumn(at.Sheet, at.Row, at.Col, v, "", byName)
					return r, nil
				}
				r, err := grid.ParseRef(v, func(n string) bool { return wb.Sheet(n) != nil })
				if err != nil || r.Range == nil || r.Range.R2 == grid.MaxRows || r.Range.C2 == grid.MaxCols {
					return "", fmt.Errorf("--%s %s: give a column of the chart's table by its header or letter, or cells, like B4:B14 or Sales!B4:B14", flag, v)
				}
				on := home
				if r.Sheet != "" {
					on = r.Sheet
				}
				s := wb.Sheet(on)
				if s == nil {
					return "", fmt.Errorf("--%s %s: sheet %q not found", flag, v, on)
				}
				if flag != "x" && r.Range.Rows() > 1 && r.Range.Cols() > 1 {
					return "", fmt.Errorf("--%s %s: a series is one column or one row; repeat --%s for more", flag, v, flag)
				}
				return xlsx.ChartRef(s.Name, *r.Range), nil
			}
			if x != "" {
				if ed.Categories, err = ref("x", x); err != nil {
					return err
				}
			}
			for _, l := range []struct {
				flag string
				in   []string
				out  *[]string
			}{{"y", y, &ed.Values}, {"add", add, &ed.Add}} {
				for _, v := range l.in {
					r, err := ref(l.flag, v)
					if err != nil {
						return err
					}
					*l.out = append(*l.out, r)
				}
			}
			if _, at, byName := chartColumn(wb, sheet, cell, against); byName {
				a.tookColumn(at.Sheet, at.Row, at.Col, against, "", true)
			}
			for _, d := range drop {
				if r, err := ref("drop", d); err == nil {
					d = r
				}
				ed.Drop = append(ed.Drop, d)
			}
			if ed.Title == "" && ed.First+ed.Last == 0 && ed.Categories == "" && len(ed.Values)+len(ed.Add)+len(ed.Drop) == 0 && !house && subtitle+focus+against+typ == "" {
				return errors.New("nothing to change: give --through, --from, --x, --y, --add, --drop, --title, --focus, --against, --subtitle, --type or --house")
			}
			res, err := xlsx.SetChart(args[0], sheet, cell, ed, a.dryRun)
			if err != nil {
				return err
			}
			a.trackBytes(args[0], res.Before, res.After)
			at := chartRefText(sheet, cell)
			if res.Spec != nil {
				if ed.House {
					res.Notes = append(res.Notes, reconsider(*res.Spec)...)
				} else {
					for _, n := range []string{atOdds(*res.Spec), doubted(*res.Spec), sameGreys(*res.Spec)} {
						if n != "" {
							res.Notes = append(res.Notes, n)
						}
					}
				}
			}
			if a.json {
				return a.printJSON(chartSetResult{args[0], at, res.Was.Shown(), res.Now.Shown(), res.Notes, a.dryRun})
			}
			a.printDryRun()
			a.printf("%s: %s\n", at, chartLine(res.Now.Shown()))
			if res.Spec != nil {
				a.hint("sheets render %s %s", shellQuote(args[0]), shellQuote(sheet))
			}
			for _, n := range res.Notes {
				a.printf("note: %s\n", n)
			}
			return nil
		},
	}
	f := cmd.Flags()
	f.StringVar(&through, "through", "", "the last row (14) or column (N) of its data")
	f.StringVar(&from, "from", "", "the first row or column of its data")
	f.StringVar(&x, "x", "", "the cells of the categories")
	f.StringSliceVar(&y, "y", nil, "the cells of every series' values (repeat or separate with commas)")
	f.StringSliceVar(&add, "add", nil, "one more series: a column of the table by its header or letter, or cells")
	f.StringSliceVar(&drop, "drop", nil, "a series to leave out, by its name or cells")
	f.StringVar(&title, "title", "", "the chart's title")
	f.StringVar(&subtitle, "subtitle", "", "the line under the title")
	f.Var((*oneName)(&focus), "focus", "what the chart is about: a series or a category (none: nothing stands out)")
	f.StringVar(&against, "against", "", "the column the values are held against (none: nothing)")
	f.StringVarP(&typ, "type", "t", "", "column, bar, line, area, pie, scatter, or stacked column, bar or area")
	f.BoolVar(&house, "house", false, "draw it anew in the house style; the look it has goes")
	return cmd
}

// chartBook opens a workbook to change a chart in.
func chartBook(path string) (*grid.Workbook, error) {
	if err := xlsxOnly(path, "it holds no charts"); err != nil {
		return nil, err
	}
	return book.Open(path)
}

// chartPlace reads where a chart is: its sheet and the cell it is anchored
// at, "" for the one chart of a sheet named alone.
func chartPlace(wb *grid.Workbook, ref string) (sheet, cell string, err error) {
	r, err := grid.ParseRef(ref, func(n string) bool { return wb.Sheet(n) != nil })
	switch {
	case err == nil && r.Sheet != "" && r.Range != nil:
		return r.Sheet, r.Range.String(), nil
	case err == nil && r.Sheet != "":
		return r.Sheet, "", nil
	case err == nil && r.Range != nil:
		return "", "", errors.New("give the chart's sheet and anchor cell, like Sales!H2 (sheets chart list shows them)")
	}
	return strings.Trim(ref, "'"), "", nil // a chart sheet, which holds no cells
}

func chartRefText(sheet, cell string) string {
	if cell == "" {
		return grid.QuoteSheet(sheet)
	}
	return grid.QuoteSheet(sheet) + "!" + cell
}

// chartHome is the sheet a chart reads.
func chartHome(wb *grid.Workbook, sheet, cell string) string {
	home := sheet
	if s := wb.Sheet(sheet); s != nil {
		for _, c := range s.Charts {
			if !strings.EqualFold(c.Anchor, cell) {
				continue
			}
			for _, sr := range c.Series {
				if r, err := grid.ParseRef(sr.Values, nil); err == nil && r.Sheet != "" {
					home = r.Sheet
				}
			}
		}
	}
	return home
}

// chartColumn is the cells of another column of the table a chart reads, the
// first of them, and whether v is its header or its letter: "" where v is no
// such thing, or the chart's series are rows.
func chartColumn(wb *grid.Workbook, sheet, cell, v string) (ref string, at xlsx.CellAt, byName bool) {
	s := wb.Sheet(sheet)
	if s == nil || strings.TrimSpace(v) == "" {
		return "", at, false
	}
	for _, c := range s.Charts {
		if !strings.EqualFold(c.Anchor, cell) || len(c.Series) == 0 {
			continue
		}
		vals, err := grid.ParseRef(c.Series[0].Values, nil)
		if err != nil || vals.Range == nil || vals.Range.C1 != vals.Range.C2 || vals.Range.R1 < 2 {
			return "", at, false
		}
		on, r := wb.Sheet(vals.Sheet), *vals.Range
		if on == nil {
			return "", at, false
		}
		head := r.R1 - 1
		if n, err := grid.ParseRef(c.Series[0].Name, nil); err == nil && n.Range != nil && strings.EqualFold(n.Sheet, vals.Sheet) {
			head = n.Range.R1
		}
		col := 0
		for k := 1; k <= on.Used().C2; k++ {
			if h := wb.Value(on, head, k); h != nil && strings.EqualFold(strings.TrimSpace(grid.Display(h, wb.FormatOf(h), wb.Date1904)), strings.TrimSpace(v)) {
				col, byName = k, true
				break
			}
		}
		if col == 0 {
			k, ok := grid.ColIndex(strings.ToUpper(strings.TrimSpace(v)))
			if !ok || k > on.Used().C2 {
				return "", at, false
			}
			col = k
		}
		return xlsx.ChartRef(on.Name, grid.Range{R1: r.R1, C1: col, R2: r.R2, C2: col}), xlsx.CellAt{Sheet: on.Name, Row: r.R1, Col: col}, byName
	}
	return "", at, false
}
