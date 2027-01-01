package cli

import (
	"errors"
	"fmt"
	"os"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/undo"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type structResult struct {
	File     string   `json:"file"`
	Done     string   `json:"done"`
	look     bool     // Done needs a look
	Sheets   []string `json:"sheets,omitempty"` // sheet order afterwards
	Removed  int      `json:"removed_values,omitempty"`
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

// edit opens a file, runs fn, saves (unless dry run) and reports.
func (a *app) edit(file string, create bool, fn func(ed book.Editor, res *structResult) error) error {
	ed, err := a.lineEditor(file, create)
	if err != nil {
		return err
	}
	defer ed.Close()
	res := &structResult{File: file, DryRun: a.dryRun}
	if err := fn(ed, res); err != nil {
		return err
	}
	if err := ed.Save(a.dryRun); err != nil {
		return err
	}
	a.track(file, ed)
	res.Warnings = append(res.Warnings, ed.Warnings()...)
	if a.json {
		return a.printJSON(res)
	}
	a.printDryRun()
	a.say(res.look, "%s\n", res.Done)
	if len(res.Sheets) > 0 {
		a.say(false, "sheets: %s\n", strings.Join(res.Sheets, ", "))
	}
	a.printWarnings(res.Warnings)
	return nil
}

func (a *app) printDryRun() {
	if a.dryRun {
		a.printf("dry run: nothing was saved\n")
	}
}

// lineSpec parses Sheet!5, Sheet!5:9, 5 (rows) or Sheet!C, C:E (columns).
func lineSpec(wb *grid.Workbook, spec string, cols bool) (string, int, int, error) {
	sheet, part := "", spec
	if i := strings.LastIndex(spec, "!"); i >= 0 {
		sheet, part = spec[:i], spec[i+1:]
		if n := len(sheet); n > 1 && sheet[0] == '\'' && sheet[n-1] == '\'' {
			sheet = strings.ReplaceAll(sheet[1:n-1], "''", "'")
		}
	}
	if sheet == "" {
		if s := wb.FirstVisible(); s != nil {
			sheet = s.Name
		}
	} else if s := wb.Sheet(sheet); s != nil {
		sheet = s.Name
	} else {
		return "", 0, 0, wb.NoWorksheet(sheet)
	}
	lo, hi, ok := strings.Cut(part, ":")
	if !ok {
		hi = lo
	}
	parse := func(s string) (int, bool) {
		s = strings.TrimPrefix(strings.TrimSpace(s), "$")
		if cols {
			return grid.ColIndex(s)
		}
		n, err := strconv.Atoi(s)
		return n, err == nil && n >= 1 && n <= grid.MaxRows
	}
	a, ok1 := parse(lo)
	b, ok2 := parse(hi)
	if !ok1 || !ok2 {
		for _, end := range []string{lo, hi} {
			switch n, err := strconv.Atoi(strings.TrimPrefix(strings.TrimSpace(end), "$")); {
			case !cols && (err == nil || errors.Is(err, strconv.ErrRange)) && (n > grid.MaxRows || n < 1):
				return "", 0, 0, fmt.Errorf("%q: a sheet has rows 1 to %d", spec, grid.MaxRows)
			}
		}
		if cols {
			return "", 0, 0, fmt.Errorf("%q: give columns like Sheet!C or Sheet!C:E", spec)
		}
		return "", 0, 0, fmt.Errorf("%q: give rows like Sheet!5 or Sheet!5:9", spec)
	}
	return sheet, min(a, b), max(a, b), nil
}

func (a *app) linesCmd(cols bool) *cobra.Command {
	unit, example, other := "rows", "Sales!5", "Sales!5:9"
	if cols {
		unit, example, other = "cols", "Sales!C", "Sales!C:E"
	}
	word := map[bool]string{false: "row", true: "column"}[cols]
	cmd := &cobra.Command{
		Use:   unit + " insert|delete|group|ungroup|fold|unfold <file> <" + word + "s>",
		Short: "Insert, delete, group or fold " + word + "s, keeping formulas pointed at the right cells",
		Long: fmt.Sprintf(`Insert or delete %[1]ss. References move with the cells, on every sheet:
formulas, names, merged cells, conditional formats, validations, filters and
tables. Formulas that pointed into deleted %[1]ss become #REF!, and sheets
lists them.

  sheets %[2]s insert book.xlsx %[3]s -n 2   # two new %[1]ss before %[3]s
  sheets %[2]s insert book.xlsx %[4]s   # as many as the range has, before its first
  sheets %[2]s delete book.xlsx %[4]s

Group them (Data > Group in Excel), to fold them away and open them again:

  sheets %[2]s group book.xlsx %[4]s         # --fold hides them at once
  sheets %[2]s fold book.xlsx %[4]s          # unfold shows them
  sheets %[2]s ungroup book.xlsx %[4]s`, word, unit, example, other),
	}
	if cols {
		cmd.Long += `

In an Excel table, name the column instead: only the table's rows move, as in
Excel. The formula is filled down, and stays the column's.

  sheets cols insert book.xlsx 'Sales[Net]' '=[@Price]-[@Cost]' --before Margin
  sheets cols delete book.xlsx 'Sales[Net]'`
	}
	var count int
	var before string
	insert := &cobra.Command{
		Use:   "insert <file> <" + word + ">",
		Short: "Insert empty " + word + "s before the given one",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if table, name, ok := tableColumnSpec(args[1]); ok && cols {
				if cmd.Flags().Changed("count") {
					return errors.New("-n goes with sheet columns; a table's columns are added one by one, each with its name")
				}
				text := ""
				if len(args) == 3 {
					if text = strings.TrimSpace(args[2]); !strings.HasPrefix(text, "=") {
						return fmt.Errorf("%q is not a formula: it begins with =, like '=[@Price]*2'", args[2])
					}
				}
				return a.addTableColumn(args[0], table, name, before, text)
			}
			if len(args) == 3 || before != "" {
				return errors.New("a formula and --before go with a column of an Excel table: sheets cols insert <file> 'Sales[Net]' '=[@Price]*2' --before Margin")
			}
			if count < 1 {
				return errors.New("-n must be at least 1")
			}
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				sheet, at, to, err := lineSpec(ed.Workbook(), args[1], cols)
				if err != nil {
					return err
				}
				if count, err = insertCount(sheet, at, to, count, cmd.Flags().Changed("count"), cols); err != nil {
					return err
				}
				if cols {
					err = ed.InsertCols(sheet, at, count)
				} else {
					err = ed.InsertRows(sheet, at, count)
				}
				if err != nil {
					return err
				}
				res.Done = fmt.Sprintf("inserted %s before %s (new: %s)", plural(count, word), lineRef(sheet, at, at, cols), lineRef(sheet, at, at+count-1, cols))
				return nil
			})
		},
	}
	insert.Flags().IntVarP(&count, "count", "n", 1, "how many "+word+"s")
	if cols {
		insert.Use = "insert <file> <column | 'Table[New column]' ['=formula']>"
		insert.Short = "Insert empty columns before the given one, or a column into an Excel table"
		insert.Args = cobra.RangeArgs(2, 3)
		insert.Flags().StringVar(&before, "before", "", "the table's column to put the new one before (default: at the end)")
	}
	del := &cobra.Command{
		Use:   "delete <file> <" + word + "s>",
		Short: "Delete " + word + "s",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if table, name, ok := tableColumnSpec(args[1]); ok && cols {
				return a.deleteTableColumn(args[0], table, name)
			}
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				wb := ed.Workbook()
				sheet, from, to, err := lineSpec(wb, args[1], cols)
				if err != nil {
					return err
				}
				rg := grid.Range{R1: from, C1: 1, R2: to, C2: grid.MaxCols}
				if cols {
					rg = grid.Range{R1: 1, C1: from, R2: grid.MaxRows, C2: to}
				}
				wb.Sheet(sheet).Each(rg, func(int, int, *grid.Cell) { res.Removed++ })
				if cols {
					err = ed.DeleteCols(sheet, from, to)
				} else {
					err = ed.DeleteRows(sheet, from, to)
				}
				if err != nil {
					return err
				}
				res.Done = fmt.Sprintf("deleted %s (%s)", lineRef(sheet, from, to, cols), plural(res.Removed, "value"))
				if res.Removed > 0 {
					a.offerUndo = args[0]
				}
				return nil
			})
		},
	}
	cmd.AddCommand(insert, del)
	a.groupCmds(cmd, cols, word)
	return cmd
}

// insertCount is how many lines an insert adds: as many as the range has,
// as in Excel with those lines selected, or n before a single line.
func insertCount(sheet string, from, to, n int, given, cols bool) (int, error) {
	size := to - from + 1
	if size == 1 || given && n == size {
		last, word := grid.MaxRows, "rows"
		if cols {
			last, word = grid.MaxCols, "columns"
		}
		if room := last - from + 1; n > room {
			return 0, fmt.Errorf("cannot insert %d %s at %s: only %d fit before the end of the sheet", n, word, lineRef(sheet, from, from, cols), room)
		}
		return n, nil
	}
	if given {
		return 0, fmt.Errorf("%s is %d lines, and -n says %d: give the range alone (%s), or the first line and the count (%s -n %d)",
			lineRef(sheet, from, to, cols), size, n, lineRef(sheet, from, to, cols), lineRef(sheet, from, from, cols), n)
	}
	return size, nil
}

// oneColumn refuses a range of a table's columns where one is meant.
func oneColumn(table, name string) error {
	if strings.Contains(name, "]:[") || strings.Contains(name, "],[") {
		return fmt.Errorf("%s[%s] is more than one column: give one, like '%s[Net]', and run it for each", table, name, table)
	}
	return nil
}

// tableColumnSpec reads Table[Column]: the column as Excel writes it, its
// special characters escaped or not.
func tableColumnSpec(spec string) (table, column string, ok bool) {
	table, rest, ok := strings.Cut(spec, "[")
	if !ok || !strings.HasSuffix(rest, "]") {
		return "", "", false
	}
	return strings.Trim(strings.TrimSpace(table), "'"), formula.UnescapeColumn(strings.TrimSuffix(rest, "]")), true
}

func (a *app) addTableColumn(file, table, name, before, text string) error {
	if err := oneColumn(table, name); err != nil {
		return err
	}
	return a.edit(file, false, func(ed book.Editor, res *structResult) (err error) {
		res.Done, err = a.insertTableColumn(ed, table, name, before, text)
		return err
	})
}

func (a *app) insertTableColumn(ed book.Editor, table, name, before, text string) (string, error) {
	f, err := a.sheetTableRefs(ed.Workbook(), strings.TrimPrefix(text, "="))
	if err != nil {
		return "", err
	}
	tc, err := ed.AddTableColumn(table, name, before, f)
	if err != nil {
		return "", err
	}
	done := fmt.Sprintf("added column %s to Excel table %s (%s)", name, tc.Table, tc.Column)
	if tc.Filled > 0 {
		done += fmt.Sprintf(", filled =%s in %s", strings.TrimPrefix(text, "="), plural(tc.Filled, "row"))
	}
	if tc.Like != "" {
		done += fmt.Sprintf("; it took the look of column %s (%s), as Excel does", tc.Like, tc.Code)
	}
	if tc.Bare {
		done += "; it has no look, as in Excel, which takes it from the cells left of it (sheets copy --format gives it another column's)"
	}
	if tc.Moved != "" {
		done += "; the cells right of the table moved right (" + tc.Moved + ")"
	}
	return done, nil
}

func (a *app) deleteTableColumn(file, table, name string) error {
	if err := oneColumn(table, name); err != nil {
		return err
	}
	return a.edit(file, false, func(ed book.Editor, res *structResult) error {
		done, n, err := deleteTableColumn(ed, table, name)
		if err != nil {
			return err
		}
		res.Done, res.Removed = done, n
		a.offerUndo = file
		return nil
	})
}

func deleteTableColumn(ed book.Editor, table, name string) (string, int, error) {
	wb := ed.Workbook()
	tc, err := ed.DeleteTableColumn(table, name)
	if err != nil {
		return "", 0, err
	}
	n := 0
	if sheet, rg, err := analyze.Resolve(wb, tc.Column); err == nil && rg != nil {
		wb.Sheet(sheet).Each(*rg, func(int, int, *grid.Cell) { n++ })
	}
	done := fmt.Sprintf("deleted column %s of Excel table %s (%s, %s)", name, tc.Table, tc.Column, plural(n, "value"))
	if tc.Moved != "" {
		done += "; the cells right of the table moved left (" + tc.Moved + ")"
	}
	return done, n, nil
}

func lineRef(sheet string, a, b int, cols bool) string {
	s, e := strconv.Itoa(a), strconv.Itoa(b)
	if cols {
		s, e = grid.ColName(a), grid.ColName(b)
	}
	ref := grid.QuoteSheet(sheet) + "!" + s
	if a != b {
		ref += ":" + e
	}
	return ref
}

func (a *app) sheetCmd() *cobra.Command {
	cmd := &cobra.Command{
		Use:   "sheet add|rename|delete|copy|redate|move|hide|show <file> ...",
		Short: "Add, rename, delete, copy, redate, move, hide or show sheets",
		Long: `Manage sheets. Renaming updates every reference to the sheet: formulas on
all sheets, names, conditional formats, validations, chart ranges and pivot
sources. Deleting refuses while formulas elsewhere still refer to the sheet,
unless --force (those references then become #REF!, as in Excel).`,
	}
	var before, after string
	var from string
	var first, last, force bool
	report := func(ed book.Editor, res *structResult) {
		res.Sheets = a.sheetList(ed)
	}
	add := &cobra.Command{
		Use:   "add <file> <name>",
		Short: "Add an empty sheet (creates the file if needed)",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			return a.edit(args[0], true, func(ed book.Editor, res *structResult) error {
				if before != "" && after != "" {
					return errors.New("--before and --after are two places: give one")
				}
				if err := ed.AddSheet(args[1], before, after); err != nil {
					return err
				}
				res.Done = "added sheet " + grid.QuoteSheet(args[1])
				report(ed, res)
				return nil
			})
		},
	}
	add.Flags().StringVar(&before, "before", "", "place before this sheet")
	add.Flags().StringVar(&after, "after", "", "place after this sheet")
	rename := &cobra.Command{
		Use:   "rename <file> <sheet> <new-name>",
		Short: "Rename a sheet and every reference to it",
		Args:  cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				refs := len(ed.References(args[1]))
				if err := ed.RenameSheet(args[1], args[2]); err != nil {
					return err
				}
				res.Done = fmt.Sprintf("renamed %s to %s", grid.QuoteSheet(args[1]), grid.QuoteSheet(args[2]))
				if refs > 0 {
					res.Done += fmt.Sprintf(" (%s updated)", plural(refs, "reference"))
				}
				report(ed, res)
				return nil
			})
		},
	}
	del := &cobra.Command{
		Use:   "delete <file> <sheet>",
		Short: "Delete a sheet",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				s := ed.Workbook().Sheet(args[1])
				if s == nil {
					return ed.Workbook().NoWorksheet(args[1])
				}
				name := s.Name
				if refs := ed.References(name); len(refs) > 0 && !force {
					list := strings.Join(refs[:min(len(refs), 10)], ", ")
					if len(refs) > 10 {
						list += fmt.Sprintf(", … %d more", len(refs)-10)
					}
					if err := xlsx.CheckSpanEnd(ed.Workbook(), name, "delete"); err != nil {
						return fmt.Errorf("%w (used in %s)", err, list)
					}
					return fmt.Errorf("%s is still used in %s: %s; fix those first or pass --force (they become #REF!)", grid.QuoteSheet(name), plural(len(refs), "place"), list)
				}
				s.Each(s.Used(), func(int, int, *grid.Cell) { res.Removed++ })
				if err := ed.DeleteSheet(name); err != nil {
					return err
				}
				res.Done = fmt.Sprintf("deleted sheet %s (%s)", grid.QuoteSheet(name), plural(res.Removed, "value"))
				a.offerUndo = args[0]
				report(ed, res)
				return nil
			})
		},
	}
	del.Flags().BoolVar(&force, "force", false, "delete even if other formulas refer to the sheet")
	cp := &cobra.Command{
		Use:   "copy <file> <sheet> <new-name>",
		Short: "Duplicate a sheet's cells and formatting",
		Long: `Copy a sheet's cells and formatting, with its tables, rules and names.

  sheets sheet copy book.xlsx Sales Backup
  sheets sheet copy book.xlsx Rates --from prices.xlsx   # of another workbook, only read

Across workbooks, charts and floating pictures come along. In-cell pictures
become #VALUE! with a warning. Different themes and fonts are made explicit.
Formulas reading other sheets become their values and are listed. CSV brings
values only. Omit the new name if the old one is free.`,
		Args: func(cmd *cobra.Command, args []string) error {
			if cmd.Flags().Changed("from") {
				return cobra.RangeArgs(2, 3)(cmd, args)
			}
			return cobra.ExactArgs(3)(cmd, args)
		},
		RunE: func(cmd *cobra.Command, args []string) error {
			if cmd.Flags().Changed("from") {
				return a.bringSheet(from, args)
			}
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				notes, err := ed.CopySheet(args[1], args[2])
				if err != nil {
					return err
				}
				res.Done = fmt.Sprintf("copied %s to %s", grid.QuoteSheet(args[1]), grid.QuoteSheet(args[2]))
				res.Warnings = append(res.Warnings, notes...)
				report(ed, res)
				return nil
			})
		},
	}
	cp.Flags().StringVar(&from, "from", "", "take the sheet from this workbook or CSV file")
	move := &cobra.Command{
		Use:   "move <file> <sheet>",
		Short: "Change a sheet's position",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			n := 0
			for _, set := range []bool{before != "", after != "", first, last} {
				if set {
					n++
				}
			}
			if n != 1 {
				return errors.New("give exactly one of --before, --after, --first, --last")
			}
			if strings.EqualFold(before+after, args[1]) {
				return fmt.Errorf("%s cannot go before or after itself: name another sheet", grid.QuoteSheet(args[1]))
			}
			return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
				if err := ed.MoveSheet(args[1], before, after, first, last); err != nil {
					return err
				}
				res.Done = "moved " + grid.QuoteSheet(args[1])
				report(ed, res)
				return nil
			})
		},
	}
	move.Flags().StringVar(&before, "before", "", "place before this sheet")
	move.Flags().StringVar(&after, "after", "", "place after this sheet")
	move.Flags().BoolVar(&first, "first", false, "make it the first sheet")
	move.Flags().BoolVar(&last, "last", false, "make it the last sheet")
	visibility := func(show bool) *cobra.Command {
		verb := map[bool]string{true: "show", false: "hide"}[show]
		return &cobra.Command{
			Use:   verb + " <file> <sheet>",
			Short: strings.ToUpper(verb[:1]) + verb[1:] + " a sheet",
			Args:  cobra.ExactArgs(2),
			RunE: func(cmd *cobra.Command, args []string) error {
				return a.edit(args[0], false, func(ed book.Editor, res *structResult) error {
					if err := ed.SetVisible(args[1], show); err != nil {
						return err
					}
					res.Done = map[bool]string{true: "showed ", false: "hid "}[show] + grid.QuoteSheet(args[1])
					report(ed, res)
					return nil
				})
			},
		}
	}
	cmd.AddCommand(add, rename, del, cp, a.redateCmd(), move, visibility(false), visibility(true))
	return cmd
}

// sheetList is the sheet order as the file now has it, hidden ones marked.
func (a *app) sheetList(ed book.Editor) []string {
	return ed.SheetList()
}

func (a *app) undoCmd() *cobra.Command {
	var list, force bool
	cmd := &cobra.Command{
		Use:   "undo <file>",
		Short: "Restore a file to before the last change sheets made to it",
		Long: `Saving keeps the prior version in the user cache unless SHEETS_UNDO=off.
Check stderr or undo_warning in JSON. Undo verifies the copy first.
Old copies need a matching checksum from the previous change. --list
marks those that cannot be verified. Even --force will not restore them.
For outside changes, --force keeps a recovery copy and gives its path.

Kept are the last 20 versions per file, for 30 days, and for 7 days once the
file is seen to be gone; past 1 GB in all the oldest go first. The latest
version of a file that is there and was changed in the last day always stays,
and for 90 days that of one on a disk that is away. sheets looks over them at
most once a day, in small parts as it saves.`,
		Args: cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			if list {
				if err := idle(cmd, "with --list, which restores nothing", "force"); err != nil {
					return err
				}
				entries, err := undo.List(args[0])
				if err != nil {
					return err
				}
				if a.json {
					return a.printJSON(entries)
				}
				if len(entries) == 0 {
					a.printf("no recorded changes to %s (the last %d to a file are kept, for %d days, and past %d GB in all the oldest go)\n", args[0], undo.Keep, undo.MaxAge/(24*time.Hour), undo.MaxBytes>>30)
					return nil
				}
				for i := len(entries) - 1; i >= 0; i-- {
					e := entries[i]
					note := ""
					if e.Unavailable != "" {
						note = " (cannot undo: " + e.Unavailable + ")"
					}
					a.printf("%s  %s%s\n", e.Time.Local().Format(time.DateTime), e.Command, note)
				}
				return nil
			}
			if a.dryRun {
				_, e, _, err := undo.Before(args[0], 1)
				if err != nil {
					return err
				}
				a.printDryRun()
				a.printf("would undo: %s\n", e.Command)
				return nil
			}
			before, _ := claim.Read(args[0])
			e, moved, err := undo.Undo(args[0], force)
			if err != nil {
				return err
			}
			if after, err := os.ReadFile(args[0]); err == nil && before != nil {
				// The file as it was and as it is again: what the change
				// report can say of it is the features lost and the lint;
				// the cells are not compared, and it says so.
				a.trackBytes(args[0], before, after)
				a.session.uncounted = true
			}
			if a.json {
				return a.printJSON(map[string]any{"undone": e, "moved_to": moved})
			}
			if moved != "" {
				why := "the file did not exist before, so it was moved to"
				if e.Existed {
					why = "the version edited elsewhere was kept at"
				}
				a.printf("undid %s (%s): %s %s, where it stays for %d days at most\n", e.Command, e.Time.Local().Format(time.DateTime), why, moved, undo.MaxAge/(24*time.Hour))
				return nil
			}
			a.printf("undid %s (%s)\n", e.Command, e.Time.Local().Format(time.DateTime))
			return nil
		},
	}
	cmd.Flags().BoolVar(&list, "list", false, "list recorded changes, newest first")
	cmd.Flags().BoolVar(&force, "force", false, "restore even if the file changed since")
	return cmd
}
