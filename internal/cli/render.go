package cli

import (
	"errors"
	"fmt"
	"io"
	"path/filepath"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/render"
	"github.com/spf13/cobra"
)

type renderResult struct {
	*render.Result
	File string `json:"file"`
}

func (a *app) renderCmd() *cobra.Command {
	var (
		out, format        string
		scale              float64
		noHeaders, replace bool
		maxRows, maxCols   int
	)
	cmd := &cobra.Command{
		Use:   "render <file> [sheet|range]",
		Short: "Draw a sheet as a PNG image (or HTML) to look at its formatting and charts",
		Long: `Draw a sheet, or a range of it, the way a spreadsheet app shows it: values as
formatted in the file, fonts, fills, borders, alignment, wrapped text,
merged cells, banding, and charts. Column letters and row numbers frame it
so what you see maps back to cell addresses.

The PNG is for agents that can look at images (check a format or a chart
before handing a file over); --format html gives a page for people.
Without a range, the drawing covers the used range, charts and sparkline
cells (up to 60 rows and 26 columns).

  sheets render book.xlsx Sales            # writes book-Sales.png next to book.xlsx
  sheets render book.xlsx 'Sales!A1:H30' -o check.png

Fonts approximate Excel. The output names omissions such as sparklines,
pictures, text boxes, buttons and styles.
Banding and supported Excel table styles are drawn.`,
		Args: cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := xlsxOnly(args[0], "render draws workbooks with their formatting, which a CSV file does not have; read it with sheets read, or convert it"); err != nil {
				return err
			}
			wb, err := a.open(args[0])
			if err != nil {
				return err
			}
			if err := closed(args[0], wb); err != nil {
				return err
			}
			ref := ""
			if len(args) > 1 {
				ref = args[1]
			}
			s, rg, explicit, err := target(wb, ref)
			if err != nil {
				return err
			}
			opts := render.Options{Sheet: s.Name, Scale: scale, Headers: !noHeaders, MaxRows: maxRows, MaxCols: maxCols, Workbook: wb}
			if explicit {
				opts.Range = &rg
			}
			ext := strings.ToLower(filepath.Ext(out))
			if ext == ".htm" {
				ext = ".html"
			}
			if format == "" {
				format = "png"
				if ext == ".html" {
					format = "html"
				}
			}
			if format != "png" && format != "html" {
				return fmt.Errorf("unknown --format %q (png or html)", format)
			}
			if ext != "" && ext != "."+format {
				return fmt.Errorf("-o %s: the drawing is %s, not what that name says; name it .%s (render makes .png and .html)", out, format, format)
			}
			if format == "html" {
				if err := idle(cmd, "with an HTML page, which has no pixels of its own", "scale"); err != nil {
					return err
				}
			}
			if err := atLeast(cmd, 1, "max-rows", "max-cols"); err != nil {
				return err
			}
			if replace && out == "" {
				return errors.New("give -o with --replace to name the file to replace")
			}
			if out == "" && a.held {
				return errors.New("give the drawing's file with -o: the workbook is held in memory, in no folder")
			}
			if out == "" {
				base := strings.TrimSuffix(args[0], filepath.Ext(args[0]))
				out = base + "-" + safeName(s.Name) + "." + format
			}
			if scale < 1 || scale > 4 {
				return errors.New("--scale must be between 1 and 4")
			}
			if a.dryRun {
				if err := a.publish(out, replace, nil); err != nil {
					return err
				}
				if a.json {
					return a.printJSON(map[string]any{"file": out, "sheet": s.Name, "dry_run": true})
				}
				a.printf("dry run: would draw %s to %s; nothing was written\n", grid.QuoteSheet(s.Name), out)
				return nil
			}
			var res *render.Result
			if err := a.publish(out, replace, func(w io.Writer) (err error) {
				if format == "html" {
					res, err = render.HTML(args[0], w, opts)
				} else {
					res, err = render.PNG(args[0], w, opts)
				}
				return err
			}); err != nil {
				return err
			}
			if a.json {
				return a.printJSON(renderResult{Result: res, File: out})
			}
			line := fmt.Sprintf("drew %s → %s (%dx%d", grid.QuoteSheet(res.Sheet)+"!"+res.Range, out, res.Width, res.Height)
			if format == "png" {
				line += fmt.Sprintf(" at %gx", scale)
			}
			line += ")"
			if res.Charts > 0 {
				line += ", " + plural(res.Charts, "chart")
			}
			a.printf("%s\n", line)
			if res.Of != "" {
				a.printf("only part of %s: give a range to draw another part\n", res.Of)
			}
			if res.Missing != "" {
				a.printf("not drawn: %s\n", res.Missing)
			}
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&replace, "replace", false, "replace the file named by -o")
	f.StringVarP(&out, "output", "o", "", "file to write (default: <file>-<sheet>.png next to the workbook)")
	f.StringVar(&format, "format", "", "png or html (default: from the output name, else png)")
	f.Float64Var(&scale, "scale", 2, "pixel density of the PNG")
	f.BoolVar(&noHeaders, "no-headers", false, "leave out column letters and row numbers")
	f.IntVar(&maxRows, "max-rows", 60, "rows to draw at most")
	f.IntVar(&maxCols, "max-cols", 26, "columns to draw at most")
	return cmd
}

var unsafeChars = regexp.MustCompile(`[^A-Za-z0-9._-]+`)

func safeName(s string) string {
	n := strings.Trim(unsafeChars.ReplaceAllString(s, "_"), "_")
	if n == "" {
		return "sheet"
	}
	return n
}
