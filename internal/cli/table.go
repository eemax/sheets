package cli

import (
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/spf13/cobra"
)

type tableResult struct {
	File string `json:"file"`
	Done string `json:"done"`
	book.TableChange
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

// tableCmd holds the commands on Excel tables (Insert > Table).
func (a *app) tableCmd() *cobra.Command {
	cmd := &cobra.Command{
		Use:   "table",
		Short: "Make, resize, rename, style and undo Excel tables (Insert > Table)",
		Long: `List tables with sheets info BOOK. A table grows as you type below it, fills
calculated columns and works in formulas like =SUM(Sales[Net]).

  sheets table add book.xlsx 'Data!A1:E40' --name Sales --total
  sheets table resize book.xlsx Sales A1:F60
  sheets table total book.xlsx Sales Units=average Net=sum
  sheets table remove book.xlsx Sales        back to a range

To add or remove a table's columns: sheets cols insert|delete BOOK 'Sales[Net]'.`,
	}
	run := func(file string, fn func(ed book.Editor) (book.TableChange, string, error)) error {
		ed, err := book.Edit(file, false)
		if err != nil {
			return err
		}
		defer ed.Close()
		ch, done, err := fn(ed)
		if err != nil {
			return err
		}
		if err := ed.Save(a.dryRun); err != nil {
			return err
		}
		a.track(file, ed)
		res := tableResult{File: file, Done: done, TableChange: ch, Warnings: ed.Warnings(), DryRun: a.dryRun}
		for _, m := range ch.Moved {
			if m.Beside != "" {
				a.offerUndo = file
			}
		}
		if a.json {
			return a.printJSON(res)
		}
		a.printDryRun()
		a.say(false, "%s\n", done)
		if len(ch.Unmerged) > 0 {
			a.printf("%s\n", unmergedText(ch.Unmerged))
		}
		for _, n := range ch.Notes {
			a.printf("note: %s\n", n)
		}
		for _, m := range ch.Moved {
			moved, beside := movedText(m)
			a.printf("%s\n", moved)
			if beside != "" {
				a.printf("warning: %s\n", beside)
			}
		}
		a.printWarnings(res.Warnings)
		return nil
	}

	var o book.TableOptions
	add := &cobra.Command{
		Use:   "add <file> <range> [name]",
		Short: "Make a range an Excel table; its first row is the header",
		Long: `Make a range an Excel table, as Insert > Table does. A sheet or one cell of a
block of data stands for the whole block. The first row is the header, whose
cells become text, each named; --no-header puts one in above data alone, and
the cells below it move down a row, as they do for a total row, in the table's
columns alone: what moved is said. Merged cells in the range are unmerged
and named. A range that overlaps another table, or a name that is taken, is
refused, as in Excel.`,
		Args: cobra.RangeArgs(2, 3),
		RunE: func(cmd *cobra.Command, args []string) error {
			if len(args) == 3 {
				if o.Name != "" && o.Name != args[2] {
					return fmt.Errorf("two names for the table: %s and %s", args[2], o.Name)
				}
				o.Name = args[2]
			}
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				sheet, r, err := a.tableRange(ed.Workbook(), args[1])
				if err != nil {
					return book.TableChange{}, "", err
				}
				ch, err := ed.AddTable(sheet, r, o)
				return ch, fmt.Sprintf("made %s Excel table %s", ch.Range, ch.Table), err
			})
		},
	}
	add.Flags().StringVar(&o.Name, "name", "", "the table's name (default Table1, or the first number free)")
	add.Flags().BoolVar(&o.NoHeader, "no-header", false, "the range is data alone: put a header row in above it (Column1, Column2…)")
	add.Flags().BoolVar(&o.Total, "total", false, "add a total row: the last column summed, or counted when it is not numbers")
	add.Flags().StringVar(&o.Style, "style", "", "a table style, like TableStyleLight9 or medium2, or none (default the workbook's own)")

	resize := &cobra.Command{
		Use:   "resize <file> <table> <range>",
		Short: "Give a table another range, over the same header row",
		Long: `Give a table another range, over the same header row, as Table Design > Resize
Table does. New columns are named after their headers, new rows get the
formulas of calculated columns, and references to all of a column follow.
What is left out stays in its cells. The range includes a total row.`,
		Args: cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				wb := ed.Workbook()
				on := tableSheet(wb, args[1])
				spec := args[2]
				if on != "" && !strings.Contains(spec, "!") {
					spec = grid.QuoteSheet(on) + "!" + spec
				}
				sheet, rg, err := analyze.Resolve(wb, spec)
				switch {
				case err != nil:
					return book.TableChange{}, "", err
				case rg == nil:
					return book.TableChange{}, "", fmt.Errorf("%q is no range: give the cells the table is to cover, like A1:F60", args[2])
				case on != "" && !strings.EqualFold(sheet, on):
					return book.TableChange{}, "", fmt.Errorf("Excel table %s is on sheet %s, and stays on it", args[1], grid.QuoteSheet(on))
				}
				ch, err := ed.ResizeTable(args[1], *rg)
				return ch, fmt.Sprintf("Excel table %s is now %s", ch.Table, ch.Range), err
			})
		},
	}
	rename := &cobra.Command{
		Use:   "rename <file> <table> <name>",
		Short: "Rename a table, and the formulas that name it",
		Args:  cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				ch, err := ed.RenameTable(args[1], args[2])
				return ch, fmt.Sprintf("renamed Excel table %s to %s (%s)", args[1], ch.Table, ch.Range), err
			})
		},
	}
	var off bool
	total := &cobra.Command{
		Use:   "total <file> <table> [column=function]...",
		Short: "Show a table's total row, or take it away (--off)",
		Long: `Show a table's total row, as Table Design > Total Row does: the first column
says Total, and the last is summed, or counted when it is not numbers. Name
columns to total others: sum, average, count (cells not empty), countNums,
max, min, stdDev, var or none. The cells below the table move down a row, and
up again with --off.`,
		Args: cobra.MinimumNArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			var fns []book.ColumnTotal
			for _, s := range args[2:] {
				i := strings.LastIndex(s, "=")
				if i < 1 {
					return fmt.Errorf("%q: say which column gets which function, like Units=average", s)
				}
				fns = append(fns, book.ColumnTotal{Column: s[:i], Function: s[i+1:]})
			}
			if off && len(fns) > 0 {
				return errors.New("--off takes the total row away, and takes no functions")
			}
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				ch, err := ed.SetTotals(args[1], !off, fns)
				done := fmt.Sprintf("Excel table %s has a total row (%s)", ch.Table, ch.Range)
				if off {
					done = fmt.Sprintf("took the total row off Excel table %s (%s)", ch.Table, ch.Range)
				}
				return ch, done, err
			})
		},
	}
	total.Flags().BoolVar(&off, "off", false, "take the total row away")
	style := &cobra.Command{
		Use:   "style <file> <table> <style>",
		Short: "Give a table a style, like TableStyleMedium2, or none",
		Args:  cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				ch, err := ed.SetTableStyle(args[1], args[2])
				return ch, fmt.Sprintf("restyled Excel table %s (%s)", ch.Table, ch.Range), err
			})
		},
	}
	remove := &cobra.Command{
		Use:   "remove <file> <table>",
		Short: "Turn a table back into a range: its cells stay",
		Long: `Turn a table back into a range, as Table Design > Convert to Range does. Every
cell stays, and formulas that named the table read its cells instead:
=SUM(Sales[Net]) becomes =SUM(Data!$E$2:$E$40).`,
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			return run(args[0], func(ed book.Editor) (book.TableChange, string, error) {
				ch, err := ed.RemoveTable(args[1])
				return ch, fmt.Sprintf("Excel table %s is a range again (%s)", ch.Table, ch.Range), err
			})
		},
	}
	cmd.AddCommand(add, resize, rename, total, style, remove)
	return cmd
}

// tableSheet is the sheet an Excel table is on, "" when there is none of that
// name.
func tableSheet(wb *grid.Workbook, name string) string {
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			if strings.EqualFold(t.Name, name) {
				return s.Name
			}
		}
	}
	return ""
}

// tableRange resolves the cells a new table is to have: a range as given, or
// the block of data a sheet holds or a cell is in.
func (a *app) tableRange(wb *grid.Workbook, spec string) (string, grid.Range, error) {
	sheet, rg, regions, err := analyze.ResolveWithBlocks(wb, spec)
	if err != nil {
		return "", grid.Range{}, err
	}
	s := wb.Sheet(sheet)
	if rg != nil {
		r := *rg
		if used := s.Used(); (r.R2 == grid.MaxRows || r.C2 == grid.MaxCols) && !used.Empty() {
			// Whole columns or rows: as far as there is data.
			r = r.Intersect(used)
			if r.Empty() {
				return "", grid.Range{}, fmt.Errorf("%q holds no data to make a table of", spec)
			}
		}
		if r.Rows() > 1 || r.Cols() > 1 {
			if regions != nil {
				a.leftOutOf(wb, s, r, regions)
			}
			return sheet, r, nil
		}
		if regions == nil {
			regions = analyze.Regions(wb, s)
		}
		for _, reg := range regions {
			if reg.Range.Contains(r.R1, r.C1) && !reg.IsTitle {
				block := blockOf(reg)
				a.leftOutOf(wb, s, block, regions)
				return sheet, block, nil
			}
		}
		return sheet, r, nil
	}
	var blocks []string
	var found grid.Range
	regions = analyze.Regions(wb, s)
	for _, reg := range regions {
		if reg.IsTitle || s.TableAt(reg.Range) != nil || reg.Range.Rows() == 1 && !reg.IsTable() {
			continue
		}
		found = blockOf(reg)
		blocks = append(blocks, found.String())
	}
	switch len(blocks) {
	case 0:
		return "", grid.Range{}, fmt.Errorf("sheet %s holds no block of data that is not an Excel table already: name the cells, like %s!A1:E40", grid.QuoteSheet(sheet), grid.QuoteSheet(sheet))
	case 1:
		a.leftOutOf(wb, s, found, regions)
		return sheet, found, nil
	}
	return "", grid.Range{}, fmt.Errorf("sheet %s holds %d blocks of data (%s): name the one to make a table of", grid.QuoteSheet(sheet), len(blocks), listRuns(blocks))
}

// blockOf is a region from its header row on, less the titles above it.
func blockOf(reg analyze.Region) grid.Range {
	r := reg.Range
	if reg.HeaderRow > 0 {
		r.R1 = reg.HeaderRow
	}
	return r
}

// movedText says what cells an act on a table moved, and warns of those of
// their rows that stayed.
func movedText(m book.MovedCells) (moved, beside string) {
	moved = fmt.Sprintf("moved, as in Excel: the cells below, %s, are now %s", m.From, m.To)
	if m.Beside != "" {
		beside = m.Beside + ", beside them, stayed: the rows of that block no longer line up (move the block away first)"
	}
	return moved, beside
}

// unmergedText names the merged cells an act on a table took apart.
func unmergedText(cells []string) string {
	if len(cells) > 4 {
		return fmt.Sprintf("unmerged %d ranges to make the table: %s", len(cells), listFew(cells))
	}
	return "unmerged, as a table's cells are not merged: " + strings.Join(cells, ", ")
}
