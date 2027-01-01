package cli

import (
	"fmt"
	"path/filepath"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type infoResult struct {
	Features    []string    `json:"features,omitempty"`
	ChartSheets []string    `json:"chart_sheets,omitempty"`
	File        string      `json:"file"`
	Format      string      `json:"format"`
	Bytes       *int64      `json:"bytes,omitempty"` // left out of one not written yet
	Sheets      []sheetInfo `json:"sheets"`
	Names       []nameInfo  `json:"names,omitempty"`
	// Styled counts the entries of recorded styling (sheets style --list).
	Styled int `json:"styled,omitempty"`
}

type sheetInfo struct {
	Name     string `json:"name"`
	Hidden   bool   `json:"hidden,omitempty"`
	Used     string `json:"used"`
	Formulas int    `json:"formulas"`
	Merged   int    `json:"merged_ranges,omitempty"`
	Notes    int    `json:"notes,omitempty"`
	Links    int    `json:"links,omitempty"`
	// Hidden rows and columns within the used range, as "5:9" and "C:D".
	HiddenRows []string `json:"hidden_rows,omitempty"`
	HiddenCols []string `json:"hidden_cols,omitempty"`
	// Filters in use; the rows they hide are not among the hidden rows.
	Filters []filterInfo `json:"filters,omitempty"`
	// Groups of rows and columns, those folded marked so.
	Groups  []groupInfo  `json:"groups,omitempty"`
	Charts  []grid.Chart `json:"charts,omitempty"`
	Pivots  []pivotInfo  `json:"pivot_tables,omitempty"`
	Regions []regionInfo `json:"regions"`
	More    int          `json:"more_regions,omitempty"`
}

type pivotInfo struct {
	Name  string `json:"name"`
	Range string `json:"range"`
}

func pivotTables(s *grid.Sheet, within *grid.Range) (out []pivotInfo) {
	for _, p := range s.Pivots {
		if within == nil || !p.Range.Intersect(*within).Empty() {
			at := p.Range.String()
			if p.Range.R1 == 0 {
				at = "unknown location"
			}
			out = append(out, pivotInfo{Name: p.Name, Range: at})
		}
	}
	return out
}

func (a *app) printPivots(pivots []pivotInfo) {
	for _, p := range pivots {
		a.printf("  %s  pivot table %s · stored figures; refresh in Excel\n", p.Range, p.Name)
	}
}

type regionInfo struct {
	Range   string   `json:"range"`
	Kind    string   `json:"kind"`              // table, pivot table, section (of the table above), block, cell or title
	Heading string   `json:"heading,omitempty"` // the section's heading ("West")
	Named   string   `json:"excel_table,omitempty"`
	Title   string   `json:"title,omitempty"`
	Header  int      `json:"header_row,omitempty"`
	Group   int      `json:"group_row,omitempty"`
	Rows    int      `json:"rows"`
	Cols    int      `json:"cols"`
	Total   bool     `json:"total_row,omitempty"`
	Columns []string `json:"columns,omitempty"`
	Text    string   `json:"text,omitempty"`
}

type nameInfo struct {
	Name  string `json:"name"`
	Ref   string `json:"ref"`
	Scope string `json:"scope,omitempty"`
}

const maxRegionsListed = 10

func (a *app) infoCmd() *cobra.Command {
	return &cobra.Command{
		Use:   "info <file>",
		Short: "Overview: sheets, used ranges, tables and named ranges",
		Args:  cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			wb, err := a.open(args[0])
			if err != nil {
				return err
			}
			res := infoResult{File: args[0], Format: wb.Format, Styled: wb.Styled}
			if wb.Format == "xlsx" {
				res.ChartSheets = wb.ChartSheets
				if data, err := xlsx.PeekBeside(args[0]); err == nil {
					res.Features = overview(xlsx.Unpack(data))
				}
			}
			if wb.Size < 0 && !a.held { // a script's, which writes it at its end
				data, _ := xlsx.ReadFile(args[0])
				wb.Size = int64(len(data))
			}
			if wb.Size >= 0 {
				res.Bytes = &wb.Size
			}
			for _, s := range wb.Sheets {
				res.Sheets = append(res.Sheets, describeSheet(wb, s))
			}
			for _, n := range wb.Names {
				n.Ref = formula.Shown(n.Ref)
				res.Names = append(res.Names, nameInfo(n))
			}
			if a.json {
				return a.printJSON(res)
			}
			a.printInfo(res)
			return nil
		},
	}
}

func describeSheet(wb *grid.Workbook, s *grid.Sheet) sheetInfo {
	si := sheetInfo{Name: s.Name, Hidden: s.Hidden, Notes: len(s.Notes), Links: len(s.Links)}
	si.Pivots = pivotTables(s, nil)
	used := s.Used()
	if used.Empty() {
		return si
	}
	si.Used = used.String()
	si.Merged = len(s.Merges)
	si.HiddenCols = hiddenRuns(s.HiddenCols, used.C1, used.C2, grid.ColName)
	si.Filters, si.HiddenRows = filtersOver(wb, s, used)
	si.Groups = groupsOf(s, grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols})
	for _, c := range s.Charts {
		si.Charts = append(si.Charts, c.Shown())
	}
	s.Each(used, func(_, _ int, c *grid.Cell) {
		if c.Formula != "" {
			si.Formulas++
		}
	})
	regions := analyze.Regions(wb, s)
	for i, reg := range regions {
		if i == maxRegionsListed {
			si.More = len(regions) - i
			break
		}
		si.Regions = append(si.Regions, describeRegion(wb, s, reg))
	}
	return si
}

func describeRegion(wb *grid.Workbook, s *grid.Sheet, reg analyze.Region) regionInfo {
	ri := regionInfo{Range: reg.Range.String(), Rows: reg.Range.Rows(), Cols: reg.Range.Cols()}
	if t := s.TableAt(reg.Range); t != nil {
		ri.Named = t.Name
	}
	switch {
	case reg.Range.Rows() == 1 && reg.Range.Cols() == 1:
		ri.Kind = "cell"
		if reg.IsTitle {
			ri.Kind = "title"
		}
		c := wb.Value(s, reg.Range.R1, reg.Range.C1)
		ri.Text = grid.Truncate(grid.Display(c, wb.FormatOf(c), wb.Date1904), 60)
	case reg.Continues > 0:
		ri.Kind = "section"
		ri.Header = reg.Continues
		ri.Heading = analyze.HeadingText(s, reg)
		ri.Rows = max(reg.Body.Rows(), 0)
		ri.Total = reg.TotalRow > 0
	case reg.IsTable():
		ri.Kind = "table"
		ri.Heading = analyze.HeadingText(s, reg)
		ri.Header = reg.HeaderRow
		ri.Group = reg.GroupRow
		ri.Rows = reg.Body.Rows()
		ri.Total = reg.TotalRow > 0
		if reg.TitleRows > 0 {
			s.Each(grid.Range{R1: reg.Range.R1, C1: reg.Range.C1, R2: reg.Range.R1, C2: reg.Range.C2}, func(_, _ int, c *grid.Cell) {
				ri.Title = grid.Truncate(c.Text, 60)
			})
		}
		for col := reg.Range.C1; col <= reg.Range.C2; col++ {
			label := analyze.ColumnLabel(wb, s, reg, col)
			if label == "" {
				label = "(" + grid.ColName(col) + ")"
			}
			ri.Columns = append(ri.Columns, label)
		}
	default:
		ri.Kind = "block"
	}
	for _, p := range s.Pivots {
		if reg.IsTable() && p.Range.Intersect(reg.Range) == reg.Range {
			ri.Kind = "pivot table"
			break
		}
	}
	return ri
}

func (a *app) printInfo(res infoResult) {
	size := "not written yet" // a workbook held in memory, whose file nobody asked for
	if res.Bytes != nil {
		size = humanBytes(*res.Bytes)
	}
	a.printf("%s · %s · %s · %s\n", filepath.Base(res.File), res.Format, size, plural(len(res.Sheets), "sheet"))
	if len(res.Features) > 0 || len(res.ChartSheets) > 0 {
		items := res.Features
		if len(res.ChartSheets) > 0 {
			items = append(items, "chart sheets: "+listFew(res.ChartSheets))
		}
		a.printf("also: %s\n", strings.Join(items, ", "))
	}
	best, bestCells := "", -1
	for _, s := range res.Sheets {
		var meta []string
		if s.Hidden {
			meta = append(meta, "hidden")
		}
		if s.Used == "" {
			meta = append(meta, "empty")
		} else {
			meta = append(meta, s.Used)
		}
		if s.Formulas > 0 {
			meta = append(meta, plural(s.Formulas, "formula"))
		}
		if s.Merged > 0 {
			meta = append(meta, plural(s.Merged, "merged range"))
		}
		if len(s.Charts) > 0 {
			meta = append(meta, plural(len(s.Charts), "chart"))
		}
		if s.Notes > 0 {
			meta = append(meta, plural(s.Notes, "note"))
		}
		if s.Links > 0 {
			meta = append(meta, plural(s.Links, "link"))
		}
		meta = append(meta, hiddenAndGrouped(s.HiddenRows, s.HiddenCols, s.Groups)...)
		meta = append(meta, filterSaid(s.Filters, false)...)
		a.printf("%s  %s\n", s.Name, strings.Join(meta, " · "))
		a.printPivots(s.Pivots)
		for _, r := range s.Regions {
			a.printf("  %s\n", regionLine(r))
			if (r.Kind == "table" || r.Kind == "pivot table") && !s.Hidden && r.Rows*r.Cols > bestCells {
				best, bestCells = s.Name, r.Rows*r.Cols
			}
		}
		if s.More > 0 {
			a.printf("  … %s\n", plural(s.More, "more region"))
		}
		for _, c := range s.Charts {
			a.printf("  %s  %s\n", c.Anchor, chartLine(c))
		}
		if best == "" && !s.Hidden && s.Used != "" {
			best = s.Name
		}
	}
	if len(res.Names) > 0 {
		var parts []string
		for _, n := range res.Names {
			p := n.Name + "=" + n.Ref
			if n.Scope != "" {
				p += " (" + n.Scope + ")"
			}
			parts = append(parts, p)
		}
		a.printf("names: %s\n", strings.Join(parts, ", "))
	}
	if res.Styled > 0 {
		a.printf("styling: %s recorded, which fmt keeps (sheets style --list)\n", plural(res.Styled, "entry"))
	}
	notes, links := 0, 0
	for _, s := range res.Sheets {
		notes, links = notes+s.Notes, links+s.Links
	}
	if notes > 0 {
		a.printf("notes: %s on cells (sheets note %s --list)\n", plural(notes, "note"), shellQuote(res.File))
	}
	if links > 0 {
		a.printf("links: %s on cells (sheets link %s --list)\n", plural(links, "hyperlink"), shellQuote(res.File))
	}
	if best != "" {
		a.hint("sheets peek %s %s", shellQuote(res.File), shellQuote(best))
	}
}

func regionLine(r regionInfo) string {
	switch r.Kind {
	case "cell":
		return fmt.Sprintf("%s  %q", r.Range, r.Text)
	case "title":
		return fmt.Sprintf("%s  title %q", r.Range, r.Text)
	case "table", "pivot table":
		parts := []string{r.Range + "  " + r.Kind}
		if r.Named != "" {
			parts[0] = r.Range + "  Excel table " + r.Named
		}
		if r.Title != "" {
			parts[0] += fmt.Sprintf(" %q", r.Title)
		}
		rows := plural(r.Rows, "row")
		if r.Total {
			rows += " + total"
		}
		if r.Heading != "" {
			parts = append(parts, fmt.Sprintf("section %q", r.Heading))
		}
		parts = append(parts, rows, headerList(r.Columns, 8))
		return strings.Join(parts, " · ")
	case "section":
		if r.Rows == 0 && r.Total {
			return fmt.Sprintf("%s  total row of the table above", r.Range)
		}
		line := r.Range + "  section of the table above"
		if r.Heading != "" {
			line = fmt.Sprintf("%s  section %q of the table above", r.Range, r.Heading)
		}
		rows := plural(r.Rows, "row")
		if r.Total {
			rows += " + total"
		}
		return line + " · " + rows
	}
	return fmt.Sprintf("%s  block %d×%d", r.Range, r.Rows, r.Cols)
}

func headerList(cols []string, n int) string {
	if len(cols) <= n {
		return strings.Join(cols, ", ")
	}
	return strings.Join(cols[:n], ", ") + fmt.Sprintf(", … (+%d)", len(cols)-n)
}

func humanBytes(n int64) string {
	switch {
	case n >= 1<<20:
		return fmt.Sprintf("%.1f MB", float64(n)/(1<<20))
	case n >= 1<<10:
		return fmt.Sprintf("%d KB", (n+512)>>10)
	}
	return fmt.Sprintf("%d B", n)
}

// hiddenRuns names the hidden runs that fall within lo..hi.
func hiddenRuns(runs []grid.Run, lo, hi int, name func(int) string) []string {
	var in []grid.Run
	for _, r := range runs {
		if from, to := max(r.From, lo), min(r.To, hi); from <= to {
			in = append(in, grid.Run{From: from, To: to})
		}
	}
	return runNames(in, name)
}

func runNames(runs []grid.Run, name func(int) string) []string {
	var out []string
	for _, r := range runs {
		if r.From == r.To {
			out = append(out, name(r.From))
		} else {
			out = append(out, name(r.From)+":"+name(r.To))
		}
	}
	return out
}

// listRuns shows the first few runs.
func listRuns(runs []string) string {
	if len(runs) > 4 {
		return strings.Join(runs[:4], ", ") + fmt.Sprintf(" and %d more", len(runs)-4)
	}
	return strings.Join(runs, ", ")
}

// The same parts that appear in the change report warn a reader what is
// in a workbook before choosing an edit. No need to enumerate its rules.
func overview(u *xlsx.Unpacked) []string {
	fs, _, err := u.FeaturesWithin(0)
	if err != nil {
		return []string{"could not list features: " + err.Error()}
	}
	seen := map[string]bool{}
	for _, f := range fs {
		switch f.Kind {
		case xlsx.FeatureMacro:
			seen["macros"] = true
		case xlsx.FeatureCellPicture:
			seen["pictures in cells"] = true
		case xlsx.FeaturePicture:
			seen["pictures"] = true
		case xlsx.FeatureControl:
			seen["controls"] = true
			if f.What == "check box" {
				seen["check boxes"] = true
			}
			if f.What == "text box" {
				seen["text boxes"] = true
			}
		case xlsx.FeatureSparkline:
			seen["sparklines"] = true
		case xlsx.FeatureShape:
			if f.TextBox {
				seen["text boxes"] = true
			} else {
				seen["shapes"] = true
			}
		}
	}
	locks := u.Protection()
	seen["workbook protection"] = locks.Structure
	seen["sheet protection"] = len(locks.Sheets) > 0
	var out []string
	for _, kind := range []string{"macros", "workbook protection", "sheet protection", "pictures", "pictures in cells", "sparklines", "text boxes", "shapes", "controls", "check boxes"} {
		if seen[kind] {
			out = append(out, kind)
		}
	}
	return out
}
