package cli

import (
	"bytes"
	"fmt"
	"path/filepath"
	"runtime"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type convertResult struct {
	From     string   `json:"from"`
	To       string   `json:"to"`
	Sheet    string   `json:"sheet,omitempty"`
	Rows     int      `json:"rows"`
	Cols     int      `json:"cols"`
	Replaced string   `json:"replaced,omitempty"` // what stood at To before
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

func (a *app) convertCmd() *cobra.Command {
	var sheet, delimiter, like string
	var bom, leave, replace bool
	cmd := &cobra.Command{
		Use:   "convert <from> <to>",
		Short: "Convert between .xlsx and .csv/.tsv",
		Long: `Convert a workbook between formats, by the files' extensions.

  sheets convert data.csv data.xlsx        # values typed: numbers, dates, %, currency
  sheets convert book.xlsx sales.csv --sheet Sales
  sheets convert export.csv export.tsv
  sheets convert book.xlsx sales.csv --like export.csv

From CSV, the sheet is named after the file, and values are typed as sheets
types input (1,200 is a number, 2026-03-01 a date, 00123 stays text); run
sheets fmt on the result for the house style. To CSV, one sheet is written
(--sheet, or the first), with values as sheets shows them: ISO dates,
percentages with %, formulas as their results. CSV is written as UTF-8,
with commas (tabs for .tsv) unless --delimiter; --bom adds the byte order
mark Excel needs to read accented letters in a UTF-8 CSV.

--like writes it as another CSV file is written: its separator, decimal
comma, quoting, encoding and line breaks. Rows and values that file holds
too are written as they stand there, so an .xlsx made from a CSV goes back
to it with only what changed, in the look it had there (950,00 for 900,00).
A CSV converted to a CSV stays as it is, byte for byte, unless --delimiter or
--bom asks for another way.

A formula whose result nobody knows has none to write: that is refused, and the cells
named. --leave-out-unknown leaves their fields empty.

sheets reads, edits and writes CSV files directly too (read, peek, query,
lint, diff, write, set, sort, replace, ...), keeping their delimiter,
encoding and line breaks; formatting needs .xlsx.`,
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			from, to := args[0], args[1]
			if _, err := book.FormatOf(from); err != nil {
				return err
			}
			kind, err := book.FormatOf(to)
			if err != nil {
				return err
			}
			wb, err := a.open(from)
			if err != nil {
				return err
			}
			if err := closed(from, wb); err != nil {
				return err
			}
			res := convertResult{From: from, To: to, DryRun: a.dryRun}
			var out []byte
			var way any // how the CSV file it makes is written
			switch kind {
			case "xlsx":
				if err := idle(cmd, "here: it is about writing a CSV file, and "+to+" is a workbook", "sheet", "delimiter", "bom", "like", "leave-out-unknown"); err != nil {
					return err
				}
				if wb.Format == "xlsx" {
					source, dest := filepath.Ext(from), filepath.Ext(to)
					if !strings.EqualFold(source, dest) {
						return fmt.Errorf("convert cannot change %s to %s. Use Save As in Excel. Changing the extension alone can make the file unreadable", source, dest)
					}
					return fmt.Errorf("%s is already a %s workbook. To duplicate it, keep the same extension", from, source)
				}
				res.Warnings = append(append(res.Warnings, keptIn(wb)...), a.formulaTexts(wb, from, to)...)
				if notice := delim.NameNotice(from); notice != "" {
					a.fileNotes(from, []string{notice})
				}
				for _, s := range wb.Sheets {
					u := s.Used()
					res.Sheet, res.Rows, res.Cols = s.Name, u.R2, u.C2
					if u.Empty() {
						res.Rows, res.Cols = 0, 0
					}
					if warning := enterNumbers(s, u); warning != "" {
						res.Warnings = append(res.Warnings, warning)
					}
				}
				if out, err = xlsx.FromWorkbookAs(wb, to); err != nil {
					return fmt.Errorf("%s: %w", from, err)
				}
			default:
				s := wb.FirstVisible()
				if sheet != "" {
					if s = wb.Sheet(sheet); s == nil {
						return wb.NoWorksheet(sheet)
					}
				}
				if s == nil {
					return fmt.Errorf("%s has no sheets", from)
				}
				res.Sheet = s.Name
				if like == "" && delimiter == "" && !bom && wb.Format == "csv" && strings.EqualFold(filepath.Ext(from), filepath.Ext(to)) {
					like = from // it stays as it is
				}
				if like != "" {
					if err := idle(cmd, "with --like, which takes these from the file it names", "delimiter", "bom"); err != nil {
						return err
					}
				}
				d := delim.DefaultDialect(to)
				d.BOM, d.Plain = bom, true
				if delimiter != "" {
					r := []rune(strings.ReplaceAll(delimiter, `\t`, "\t"))
					if len(r) != 1 || r[0] == '"' || r[0] == '\n' || r[0] == '\r' {
						return fmt.Errorf("--delimiter %q: give one character, like ';' or '\\t'", delimiter)
					}
					d.Comma = r[0]
				}
				u := s.Used()
				if !u.Empty() {
					res.Rows, res.Cols = u.R2, u.C2
				}
				var unknown, untold []string
				value := func(r, c int) (grid.Cell, grid.Format, error) {
					cell := wb.Value(s, r, c)
					if cell == nil || cell.IsEmpty() {
						return grid.Cell{}, grid.Format{}, nil
					}
					if cell.Kind == grid.Picture {
						return grid.Cell{}, grid.Format{}, fmt.Errorf("CSV cannot hold the picture in %s!%s; use read --format csv to get its description as text", grid.QuoteSheet(s.Name), grid.CellName(r, c))
					}
					if cell.Pending && cell.Formula == "" {
						untold = append(untold, grid.CellName(r, c))
						return grid.Cell{}, grid.Format{}, nil
					}
					if cell.Pending {
						unknown = append(unknown, grid.CellName(r, c))
						return grid.Cell{}, grid.Format{}, nil
					}
					return *cell, wb.FormatOf(cell), nil
				}
				var orig *delim.Origin
				if like != "" {
					if d, orig, err = a.likeFile(like, like == from); err != nil {
						return err
					}
				}
				d.Tabs = strings.EqualFold(filepath.Ext(to), ".tsv")
				var told []string
				if out, told, err = delim.Encode(res.Rows, res.Cols, value, d, orig, wb.Date1904); err != nil {
					return fmt.Errorf("%s: %w", to, err)
				}
				if len(unknown) > 0 && !leave {
					return fmt.Errorf("nothing was written: the sheets calculator cannot compute %s, and an empty field would say there is nothing there: %s; open the workbook in Excel and save it, so it stores their results, or --leave-out-unknown to leave them empty",
						plural(len(unknown), "formula"), listCells(unknown, 8))
				}
				if len(untold) > 0 && !leave {
					return fmt.Errorf("nothing was written: the file holds something in %s that is no value (%s), and an empty field would say there is nothing there; --leave-out-unknown leaves them empty", plural(len(untold), "cell"), listCells(untold, 8))
				}
				res.Warnings = append(res.Warnings, told...)
				d.Plain = false // what is typed there next is written as the file has it
				way = &d
				if len(unknown) > 0 {
					res.Warnings = append(res.Warnings, fmt.Sprintf("the sheets calculator cannot compute %s, left empty: %s (open the workbook in Excel and save it, so it stores their results)",
						plural(len(unknown), "formula"), listCells(unknown, 8)))
				}
				if len(untold) > 0 {
					res.Warnings = append(res.Warnings, fmt.Sprintf("the file holds something in %s that is no value, left empty: %s", plural(len(untold), "cell"), listCells(untold, 8)))
				}
				if others := len(wb.Sheets) - 1; others > 0 && sheet == "" {
					res.Warnings = append(res.Warnings, fmt.Sprintf("wrote sheet %s only; a CSV file holds one sheet (the others: --sheet NAME)", s.Name))
				}
			}
			if replace {
				res.Replaced = a.replaced(to, out)
				if res.Replaced != "" {
					a.offerUndo = to
				}
			} else if err := a.freeOutput(to); err != nil {
				return fmt.Errorf("%w (to replace it intentionally, use --replace)", err)
			}
			if !a.dryRun {
				if len(out) > 1<<20 && !a.held {
					// What was read is done with, and checking what is
					// written takes as much again.
					wb = nil
					runtime.GC()
				}
				if a.unchanged && a.files != nil {
					out = a.files.given[to]
				}
				if err := a.makeBook(to, out, replace); err != nil {
					return err
				}
				if way != nil && a.files != nil {
					a.files.ways[to] = way
				}
			}
			if a.json {
				return a.printJSON(res)
			}
			a.printDryRun()
			a.printf("converted %s → %s (%s, %s × %s)\n", from, to, grid.QuoteSheet(res.Sheet), plural(res.Rows, "row"), plural(res.Cols, "col"))
			if res.Replaced != "" {
				a.printf("replaced %s\n", res.Replaced)
			}
			a.printWarnings(res.Warnings)
			if kind == "xlsx" {
				a.hint("sheets fmt %s", shellQuote(to))
			} else if filepath.Ext(to) != "" {
				a.hint("sheets peek %s", shellQuote(to))
			}
			return nil
		},
	}
	f := cmd.Flags()
	f.StringVar(&sheet, "sheet", "", "the sheet to write to CSV (default: the first)")
	f.StringVar(&delimiter, "delimiter", "", `field delimiter for CSV output: ',', ';', '\t' or '|'`)
	f.StringVar(&like, "like", "", "write the CSV as this one is written: separator, decimal comma, quoting, encoding, line breaks")
	f.BoolVar(&leave, "leave-out-unknown", false, "write CSV though the results of some formulas are unknown: their fields are empty")
	f.BoolVar(&bom, "bom", false, "start a UTF-8 CSV with a byte order mark, for Excel")
	f.BoolVar(&replace, "replace", false, "replace an existing destination instead of requiring a new name")
	return cmd
}

// The stream writer takes cells directly, without the editors' InBook
// step. Apply the same rule to this sheet freshly parsed from the CSV.
func enterNumbers(s *grid.Sheet, used grid.Range) string {
	var tiny int
	var first string
	s.Each(used, func(r, col int, c *grid.Cell) {
		if c.Kind != grid.Number || c.Num == 0 || input.NumberInBook(c.Num) != 0 {
			return
		}
		if tiny == 0 {
			first = grid.QuoteSheet(s.Name) + "!" + grid.CellName(r, col)
		}
		tiny++
		c.Num = 0
	})
	if tiny == 0 {
		return ""
	}
	return fmt.Sprintf("%s too small for Excel, stored as zero (first at %s)", plural(tiny, "number"), first)
}

// replaced says what stands where a file is to go; "" for nothing, or the same.
func (a *app) replaced(path string, by []byte) string {
	if a.files != nil {
		a.unchanged = xlsx.SameSave(path, a.files.given[path], by)
		return "" // memory: who holds the files has the one before
	}
	was, err := xlsx.ReadFile(path)
	if a.unchanged = err == nil && xlsx.SameSave(path, was, by); err != nil || a.unchanged {
		return ""
	}
	what := "a CSV file of " + plural(bytes.Count(was, []byte("\n")), "line")
	if kind, _ := book.FormatOf(path); kind != "csv" {
		what = "a file that is no workbook"
		if names := xlsx.SheetsIn(was); len(names) > 0 {
			for i, n := range names {
				names[i] = grid.QuoteSheet(n)
			}
			what = "a workbook of " + plural(len(names), "sheet") + " (" + listCells(names, 5) + ")"
		}
	}
	if a.dryRun {
		what += ": nothing is written on a dry run"
	}
	return path + ", " + what
}

// likeFile is the CSV file another is to be written like. own: it is the one
// converted.
func (a *app) likeFile(path string, own bool) (delim.Dialect, *delim.Origin, error) {
	if kind, err := book.FormatOf(path); err != nil || kind != "csv" {
		return delim.Dialect{}, nil, fmt.Errorf("--like %s: name a .csv or .tsv file", path)
	}
	at, err := a.beside(path)
	if err != nil {
		return delim.Dialect{}, nil, err
	}
	data, err := xlsx.ReadFile(at)
	if err != nil {
		return delim.Dialect{}, nil, err
	}
	f, err := delim.ParseAs(data, path, book.DialectOf(at))
	if err != nil {
		return delim.Dialect{}, nil, err
	}
	a.fileNotes(path, f.Told())
	d := f.Dialect
	d.Plain = !own
	return d, &delim.Origin{File: f}, nil
}

// listCells shows the first few cells of a list.
func listCells(cells []string, n int) string {
	if len(cells) <= n {
		return strings.Join(cells, ", ")
	}
	return strings.Join(cells[:n], ", ") + fmt.Sprintf(" and %d more", len(cells)-n)
}
