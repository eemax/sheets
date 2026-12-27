package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/diff"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/undo"
	"github.com/spf13/cobra"
)

type diffResult struct {
	Old string `json:"old"`
	New string `json:"new"`
	diff.Result
}

func (a *app) diffCmd() *cobra.Command {
	var (
		since    int
		limit    int
		exitCode bool
	)
	cmd := &cobra.Command{
		Use:   "diff <old> <new> | diff <file> | diff <git's 7 arguments>",
		Short: "Show what changed between two workbooks, or since an earlier change",
		Long: `Compare two workbooks: sheets added, removed or renamed, rows and columns
added or removed, and cells whose formula, value or number format changed.
Rows and columns are aligned first, so an inserted row shows as one added
row, not as every row below it changing. Columns are known by their headings
and what they hold, rows by what is theirs alone (a name, a number), so a
sort shows as rows moved, and what changed in them besides as cells changed.
What cannot be told apart is said not to be compared.

A number typed in has changed when any digit of it has, also one its format
does not show. Results that differ only past their 15th digit, as rounding
leaves them, are no change, and are told in one line.

With one file, compare it with its state before the last change sheets made
(--since 3: before the last three), from the undo history. That is the way
to check what a command did.

It is git's diff driver for workbooks too: git diff then prints what
changed in a .xlsx file, not "Binary files differ" (git show and git log -p
with --ext-diff). Set it up once in a repository:

  git config diff.sheets.command 'sheets diff'
  echo '*.xlsx diff=sheets' >> .gitattributes

  sheets diff book.xlsx
  sheets diff before.xlsx after.xlsx`,
		Args: func(cmd *cobra.Command, args []string) error {
			if _, ok := gitDiffArgs(args); ok && !a.held { // whose files are on the disk
				return nil
			}
			return cobra.RangeArgs(1, 2)(cmd, args)
		},
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := atLeast(cmd, 1, "since"); err != nil {
				return err
			}
			if err := atLeast(cmd, 0, "limit"); err != nil {
				return err
			}
			if len(args) == 2 {
				if err := idle(cmd, "with two files, which are compared as they are", "since"); err != nil {
					return err
				}
			}
			var oldWB, newWB *grid.Workbook
			res := diffResult{}
			var head string
			if a.held && len(args) == 1 { // the undo history is on the disk
				return fmt.Errorf("no recorded changes to %s; give two files to compare", args[0])
			}
			if len(args) == 1 && os.Getenv("GIT_DIFF_PATH_TOTAL") != "" {
				// git gives an unmerged path alone.
				a.printf("* Unmerged path %s\n", args[0])
				return nil
			}
			if g, ok := gitDiffArgs(args); ok {
				var err error
				res.Old, res.New, head = g.oldName(), g.newName(), g.head()
				if oldWB, newWB, err = g.open(a); err != nil {
					// git stops at a driver that fails, and shows nothing for
					// the files after it: say why this one cannot be read.
					a.printf("%s\ncannot compare: %v\n", head, err)
					return nil
				}
			} else if len(args) == 2 {
				var err error
				if oldWB, err = a.open(args[0]); err != nil {
					return err
				}
				other, err := a.beside(args[1])
				if err != nil {
					return err
				}
				if newWB, err = a.open(other); err != nil {
					return err
				}
				res.Old, res.New = args[0], args[1]
				head = fmt.Sprintf("%s → %s", args[0], args[1])
			} else {
				data, e, current, err := undo.Before(args[0], since)
				if err == undo.ErrNothing {
					return fmt.Errorf("no recorded changes to %s; give two files to compare", args[0])
				}
				if err != nil {
					return err
				}
				if newWB, err = a.open(args[0]); err != nil {
					return err
				}
				if e.Existed {
					if oldWB, err = book.OpenBytes(filepath.Base(args[0]), data); err != nil {
						return err
					}
					a.wrong(args[0], oldWB)
				} else {
					oldWB = &grid.Workbook{Format: newWB.Format, Formats: []grid.Format{{}}}
				}
				when := e.Time.Local().Format(time.DateTime)
				res.Old = fmt.Sprintf("before: %s (%s)", e.Command, when)
				res.New = args[0]
				head = fmt.Sprintf("%s: before %s (%s) → now", args[0], e.Command, when)
				if !e.Existed {
					head += "; the file did not exist before"
				}
				if !current {
					head += "\nnote: the file was changed by something else after sheets last wrote it"
				}
			}
			res.Result = diff.Workbooks(oldWB, newWB, diff.Options{MaxCells: limit,
				Moves: true, LostRefs: true, ColumnShifts: true, Dates: true, Spills: true, Ranges: true})
			if a.json {
				if err := a.printJSON(res); err != nil {
					return err
				}
			} else {
				a.printDiff(head, res.Result)
			}
			if exitCode && !res.Same && !isGit(args) {
				return errSilent
			}
			return nil
		},
	}
	f := cmd.Flags()
	f.IntVar(&since, "since", 1, "with one file: compare with before the last N changes")
	f.IntVarP(&limit, "limit", "n", 30, "cell changes listed per sheet (0: all)")
	f.BoolVar(&exitCode, "exit-code", false, "exit 1 when the workbooks differ")
	return cmd
}

func (a *app) printDiff(head string, r diff.Result) {
	a.printf("%s\n", head)
	if r.Same {
		if len(r.Rounded) == 0 {
			a.printf("no differences\n")
			return
		}
		a.printf("no differences but in rounding\n")
	}
	for _, s := range r.Sheets {
		name := grid.QuoteSheet(s.Name)
		switch s.Status {
		case "added", "removed":
			used := ""
			if s.Used != "" {
				used = " (" + s.Used + ")"
			}
			a.printf("%s: %s%s\n", name, s.Status, used)
			continue
		}
		a.printf("%s: %s\n", name, s.Summary())
		for _, l := range s.ColsRemoved {
			a.printf("  - %s\n", span("column", l, true))
		}
		for _, l := range s.ColsAdded {
			a.printf("  + %s\n", span("column", l, true))
		}
		for _, m := range s.ColsMoved {
			a.printf("  %s\n", movedFrom("column", m.From, m.To, m.Cols, true, ""))
		}
		for _, l := range s.RowsRemoved {
			a.printf("  - %s%s\n", span("row", l, false), content(l))
			a.printRest(l)
		}
		for _, l := range s.RowsAdded {
			a.printf("  + %s%s\n", span("row", l, false), content(l))
			a.printRest(l)
		}
		for k, m := range s.RowsMoved {
			if k == diffMoves {
				a.printf("  … %s moved (--json lists them)\n", plural(len(s.RowsMoved)-k, "more run")+" of rows")
				break
			}
			a.printf("  %s\n", movedFrom("row", m.From, m.To, m.Rows, false, m.Columns))
		}
		for _, g := range s.NotCompared {
			a.printf("  not compared: %s of the old, %s of the new: %s\n", g.Old, g.New, g.Why)
		}
		for _, c := range s.Cells {
			cell := c.Cell
			if c.OldCell != "" {
				cell += " (was " + c.OldCell + ")"
			}
			line := fmt.Sprintf("  %s  %s → %s", cell, orEmpty(c.Old), orEmpty(c.New))
			if c.Note != "" {
				line += "  (" + c.Note + ")"
			}
			a.printf("%s\n", line)
		}
		if s.MoreCells > 0 {
			a.printf("  … %s (raise --limit)\n", plural(s.MoreCells, "more changed cell"))
		}
		for _, f := range s.Formats {
			a.printf("  format %s  %s → %s\n", f.Range, f.Old, f.New)
		}
	}
	for _, d := range r.Rounded {
		a.printf("%s\n", roundedText(d))
	}
	if len(r.Names) > 0 {
		var parts []string
		for _, n := range r.Names {
			switch {
			case n.Old == "":
				parts = append(parts, "+ "+n.Name+" = "+n.New)
			case n.New == "":
				parts = append(parts, "- "+n.Name)
			default:
				parts = append(parts, n.Name+": "+n.Old+" → "+n.New)
			}
		}
		a.printf("names: %s\n", strings.Join(parts, "; "))
	}
	if r.Order != nil {
		a.printf("sheet order: %s → %s\n", strings.Join(r.Order.Old, ", "), strings.Join(r.Order.New, ", "))
	}
}

// diffMoves bounds the runs of rows moved that text output lists per sheet.
const diffMoves = 5

func span(word string, l diff.Lines, cols bool) string {
	s := diffSpan(word, l.From, l.To, cols)
	if l.Columns != "" {
		s += " in " + l.Columns
	}
	return s
}

func diffSpan(word string, first, last int, cols bool) string {
	from, to := fmt.Sprint(first), fmt.Sprint(last)
	if cols {
		from, to = grid.ColName(first), grid.ColName(last)
	}
	if first == last {
		return word + " " + from
	}
	return word + "s " + from + "-" + to
}

// movedFrom names lines that moved: row 2 (was 51).
func movedFrom(word string, from, to, n int, cols bool, columns string) string {
	_, was, _ := strings.Cut(diffSpan("", from, from+n-1, cols), " ")
	s := diffSpan(word, to, to+n-1, cols)
	if columns != "" {
		s += " in " + columns
	}
	return s + " (was " + was + ")"
}

// roundedText tells of results that differ in their last digits alone.
func roundedText(d diff.Rounded) string {
	cells, differ := grid.QuoteSheet(d.Sheet)+"!"+d.First, "differs"
	if d.Cells > 1 {
		cells, differ = cells+" and "+countOf(d.Cells-1, "more result"), "differ"
	}
	return "rounding: " + cells + " " + differ + " past the 15th digit (" + d.Old + " → " + d.New + ")"
}

func content(l diff.Lines) string {
	if l.Content == "" {
		return ""
	}
	prefix := ": "
	if l.To > l.From {
		prefix = ", first: "
	}
	return prefix + l.Content
}

// printRest shows the rows of a run after its first.
func (a *app) printRest(l diff.Lines) {
	for i, t := range l.Rest[:min(len(l.Rest), diffRows)] {
		a.printf("      row %d: %s\n", l.From+1+i, orEmpty(t))
	}
	if n := l.To - l.From - diffRows; len(l.Rest) > 0 && n > 0 {
		a.printf("      … %s (--json --limit 0 lists them)\n", plural(n, "more row"))
	}
}

// diffRows bounds the rows of a run shown one by one, after its first.
const diffRows = 10

func orEmpty(s string) string {
	if s == "" {
		return "(empty)"
	}
	return s
}

// gitDiff is how git runs an external diff driver: the path, then the old
// file, its blob's hash and mode, then the new file's (/dev/null for a
// file added or deleted, with . for its hash and mode); a file renamed or
// copied adds its new path and git's message of it.
type gitDiff struct {
	path, oldFile, oldHex, newFile, newHex, newPath string
}

// gitDiffArgs tells git's arguments from a person's.
func gitDiffArgs(args []string) (gitDiff, bool) {
	if len(args) != 7 && len(args) != 9 {
		return gitDiff{}, false
	}
	if !gitHex(args[2]) || !gitMode(args[3]) || !gitHex(args[5]) || !gitMode(args[6]) {
		return gitDiff{}, false
	}
	g := gitDiff{path: args[0], oldFile: args[1], oldHex: args[2], newFile: args[4], newHex: args[5]}
	if len(args) == 9 {
		g.newPath = args[7]
	}
	return g, true
}

func isGit(args []string) bool { _, ok := gitDiffArgs(args); return ok }

func gitHex(s string) bool {
	if s == "." {
		return true
	}
	if len(s) != 40 && len(s) != 64 {
		return false
	}
	return strings.Trim(s, "0123456789abcdef") == ""
}

func gitMode(s string) bool {
	return s == "." || len(s) == 6 && strings.Trim(s, "01234567") == ""
}

// gitNothing is git's name for the side of a file added or deleted.
const gitNothing = "/dev/null"

// open reads both sides; a side git gives as /dev/null is a workbook with
// nothing in it.
func (g gitDiff) open(a *app) (*grid.Workbook, *grid.Workbook, error) {
	read := func(file string) (*grid.Workbook, error) {
		if file == gitNothing {
			return nil, nil
		}
		return a.open(file)
	}
	oldWB, err := read(g.oldFile)
	if err != nil {
		return nil, nil, fmt.Errorf("%s (before): %w", g.path, err)
	}
	newWB, err := read(g.newFile)
	if err != nil {
		return nil, nil, fmt.Errorf("%s: %w", g.path, err)
	}
	if oldWB == nil && newWB == nil {
		return nil, nil, fmt.Errorf("%s: git gave no file on either side", g.path)
	}
	if oldWB == nil {
		oldWB = &grid.Workbook{Format: newWB.Format, Formats: []grid.Format{{}}}
	}
	if newWB == nil {
		newWB = &grid.Workbook{Format: oldWB.Format, Formats: []grid.Format{{}}}
	}
	return oldWB, newWB, nil
}

func (g gitDiff) oldName() string { return "a/" + g.path }

func (g gitDiff) newName() string {
	if g.newPath != "" {
		return "b/" + g.newPath
	}
	return "b/" + g.path
}

// head is the first line git shows of a file: its name, as git names the
// sides, and what happened to it.
func (g gitDiff) head() string {
	h := "sheets diff " + g.oldName() + " " + g.newName()
	switch {
	case g.oldFile == gitNothing:
		h += " (new file)"
	case g.newFile == gitNothing:
		h += " (deleted)"
	case g.newPath != "" && g.newPath != g.path:
		h += " (renamed)"
	}
	return h
}
