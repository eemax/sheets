// Package render draws a sheet as an image (for agents that can see) or
// HTML (for people): cell values as formatted in the file, fonts, fills,
// borders, alignment, wrapping, merged cells, banding, and charts.
package render

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// Options choose what to draw.
type Options struct {
	Sheet   string      // "" for the first visible sheet
	Range   *grid.Range // nil for the used range, charts and sparkline cells
	Scale   float64     // pixel density; 2 by default
	Headers bool        // draw column letters and row numbers
	MaxRows int         // cap on rows drawn (default 60)
	MaxCols int         // cap on columns drawn (default 26)

	// Workbook is the file as read already, nil to read it here.
	Workbook *grid.Workbook

	open opening // for the tests
}

// Result describes what was drawn.
type Result struct {
	Sheet   string `json:"sheet"`
	Range   string `json:"range"`
	Of      string `json:"of,omitempty"` // the full range, when only part was drawn
	Charts  int    `json:"charts"`
	Width   int    `json:"width"`
	Height  int    `json:"height"`
	Missing string `json:"not_drawn,omitempty"` // what the drawing leaves out
}

type border struct {
	width int // in pixels at scale 1; 0 for none
	color color.RGBA
}

type look struct {
	bold, italic bool
	underline    bool // single or double: drawn single
	strike       bool
	size         float64 // points
	ink          color.RGBA
	fill         *color.RGBA
	borders      [4]border // left, top, right, bottom
	halign       string    // left, center, right, or "" (general)
	valign       string    // top, center, bottom ("" means bottom)
	wrap         bool
}

type cell struct {
	pictureID string
	picture   image.Image
	text      string
	number    bool // right-aligned by default; shown as ### when too wide
	look      *look
	span      grid.Range // merged area, for its top-left cell
	covered   bool       // inside a merged area, not its top-left cell
}

type placedChart struct {
	x, y, w, h int // pixels at scale 1, relative to the grid's origin
	chart      grid.Chart
}

// sheet is everything needed to draw a range.
type sheet struct {
	name      string
	rg        grid.Range
	of        grid.Range
	colX      []int // left edge of each column, plus the right edge of the last
	rowY      []int
	cells     map[[2]int]*cell
	gridlines bool
	charts    []placedChart
	buttons   map[[2]int]bool // cells showing a filter button: true where something is chosen
	filtered  []grid.Range    // rows under filters in use, whose numbers Excel shows blue
	wb        *grid.Workbook
	missing   []string
	data      []byte     // the file
	book      *chartBook // read with the first chart drawn
}

var defaultLook = &look{size: 11, ink: color.RGBA{0, 0, 0, 255}}

func limited(r grid.Range, opts Options) grid.Range {
	if r.Rows() > opts.MaxRows {
		r.R2 = r.R1 + opts.MaxRows - 1
	}
	if r.Cols() > opts.MaxCols {
		r.C2 = r.C1 + opts.MaxCols - 1
	}
	return r
}

// load builds the drawing model of a sheet.
func load(path string, opts Options) (*sheet, error) {
	data, err := xlsx.Peek(path)
	if err != nil {
		return nil, err
	}
	wb := opts.Workbook
	if wb == nil {
		if wb, err = xlsx.ReadBytes(data); err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
	}

	var gs *grid.Sheet
	if opts.Sheet == "" {
		gs = wb.FirstVisible()
	} else if gs = wb.Sheet(opts.Sheet); gs == nil {
		return nil, wb.NoWorksheet(opts.Sheet)
	}
	if gs == nil {
		return nil, fmt.Errorf("workbook has no sheets")
	}
	if opts.MaxRows <= 0 {
		opts.MaxRows = 60
	}
	if opts.MaxCols <= 0 {
		opts.MaxCols = 26
	}
	sh := &sheet{name: gs.Name, cells: map[[2]int]*cell{}, wb: wb, gridlines: true, data: data}

	// Name omissions across the sheet by default, but only in the
	// cells drawn when a range was requested.
	view := grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}
	if opts.Range != nil {
		view = limited(*opts.Range, opts)
	}
	// Give excelize only the rows the drawing could reach: it holds all
	// it opens. A sparkline may be on a row past the last value.
	part, cut := data, false
	if len(data) >= partFrom && opts.open != openAll || opts.open == openPart {
		rows := xlsx.SheetRows{}
		addDrawn(rows, gs, limited(view, opts))
		part, cut = xlsx.RowsOnly(data, rows)
	}
	f, err := openSheet(part, gs.Name)
	if err != nil && cut {
		part = data
		f, err = openSheet(data, gs.Name)
	}
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	defer f.Close()

	rules, sparks, _ := xlsx.RenderRules(part, gs.Name, view)
	locations, shapes := xlsx.RenderDrawings(part, gs.Name, sparks)
	if opts.Range != nil {
		sh.rg = *opts.Range
	} else {
		used := gs.Used()
		sh.rg = grid.Range{R1: 1, C1: 1, R2: max(used.R2, 1), C2: max(used.C2, 1)}
		for _, at := range locations {
			sh.rg = sh.rg.Union(at)
		}
		for _, c := range gs.Charts {
			r, col, ok := grid.ParseCell(c.Anchor)
			if !ok {
				continue
			}
			endR, endC := r+18, col+8 // a 640x360 chart covers about this much
			if tr, tc, ok := grid.ParseCell(c.To); ok {
				endR, endC = tr, tc
			} else if c.Width > 0 {
				endC = col + c.Width/64
				endR = r + c.Height/20
			}
			sh.rg = sh.rg.Union(grid.Range{R1: r, C1: col, R2: endR, C2: endC})
		}
	}
	sh.of = sh.rg
	sh.rg = limited(sh.rg, opts)
	sh.noteDrawings(view, sparks, locations, shapes)
	if v, err := f.GetSheetView(gs.Name, 0); err == nil && v.ShowGridLines != nil {
		sh.gridlines = *v.ShowGridLines
	}

	// Geometry. Excel widths count characters of the default font
	// (7 pixels each, plus 5 of padding); heights are points.
	sh.colX = []int{0}
	for c := sh.rg.C1; c <= sh.rg.C2; c++ {
		w, _ := f.GetColWidth(gs.Name, grid.ColName(c))
		px := int(math.Round(w*7 + 5))
		if w == 0 || gs.ColHidden(c) {
			px = 0
		}
		sh.colX = append(sh.colX, sh.colX[len(sh.colX)-1]+px)
	}
	// Rows the file gives no height of their own fit their text, as Excel
	// sizes them on open; the height of a row past the data is the default.
	heights := make([]int, sh.rg.Rows())
	auto := make([]bool, sh.rg.Rows())
	def, _ := f.GetRowHeight(gs.Name, grid.MaxRows)
	for r := sh.rg.R1; r <= sh.rg.R2; r++ {
		h, _ := f.GetRowHeight(gs.Name, r)
		heights[r-sh.rg.R1] = int(math.Round(h * 96 / 72))
		auto[r-sh.rg.R1] = h == def
		if gs.RowHidden(r) {
			heights[r-sh.rg.R1], auto[r-sh.rg.R1] = 0, false
		}
	}

	// Merged areas.
	merges, _ := f.GetMergeCells(gs.Name)
	for _, m := range merges {
		rg, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis())
		if err != nil {
			continue
		}
		for r := rg.R1; r <= rg.R2; r++ {
			for c := rg.C1; c <= rg.C2; c++ {
				sh.cell(r, c).covered = r != rg.R1 || c != rg.C1
			}
		}
		sh.cell(rg.R1, rg.C1).span = rg
	}

	// Values and looks, those of table styles under the cells' own.
	styled := f
	for _, t := range gs.Tables {
		if t.Range.Intersect(sh.rg).Empty() {
			continue
		}
		with, left, err := xlsx.TableLooks(part, gs.Name, sh.rg.R1, sh.rg.R2)
		if err != nil {
			for _, t := range gs.Tables {
				left = append(left, t.Name)
			}
		} else {
			styled = with
			defer with.Close()
		}
		for _, name := range left {
			sh.missing = append(sh.missing, fmt.Sprintf("the table style of Excel table %q", name))
		}
		break
	}
	omitted := map[string]bool{}
	note := func(what, where string) {
		if !omitted[what] {
			sh.missing = append(sh.missing, what+" (such as "+where+")")
			omitted[what] = true
		}
	}
	looks := map[int]*look{}
	for r := sh.rg.R1; r <= sh.rg.R2; r++ {
		for c := sh.rg.C1; c <= sh.rg.C2; c++ {
			name := grid.CellName(r, c)
			id, _ := styled.GetCellStyle(gs.Name, name)
			lk, ok := looks[id]
			if !ok {
				lk = lookOf(styled, id, name, note)
				looks[id] = lk
			}
			raw := gs.At(r, c)
			if lk == defaultLook && (raw == nil || raw.IsEmpty()) {
				continue
			}
			ce := sh.cell(r, c)
			ce.look = lk
			if raw == nil || raw.IsEmpty() {
				continue
			}
			const rich = "formatting within cells"
			if !omitted[rich] && raw.Kind == grid.Text {
				runs, _ := f.GetCellRichText(gs.Name, name)
				if len(runs) > 1 || len(runs) == 1 && runs[0].Font != nil {
					note(rich, name)
				}
			}
			// Excelize formats stored values. For a missing or stale
			// result, draw what read knows, even when that is only "?".
			v := wb.Value(gs, r, c)
			switch {
			case v.Kind == grid.Picture:
				ce.pictureID, _ = v.PictureInfo()
				ce.text = v.PictureLabel()
			case v.Pending:
				ce.text = "?"
			case v.Computed && v.Kind == grid.Number:
				ce.text = engine.FormatNumber(v.Num, wb.FormatOf(v).Code, wb.Date1904)
			case v.Computed:
				ce.text = grid.Display(v, wb.FormatOf(v), wb.Date1904)
			default:
				ce.text, _ = f.GetCellValue(gs.Name, name)
			}
			ce.number = v != nil && v.Kind == grid.Number
		}
	}

	// Filter buttons: on the first row of the sheet's filter and the
	// header rows of Excel tables that show them.
	sh.buttons = map[[2]int]bool{}
	for _, on := range filter.Of(wb, gs) {
		for c := on.Ref.C1; c <= on.Ref.C2; c++ {
			chosen, shown := on.Button(c - on.Ref.C1)
			if sh.rg.Contains(on.Ref.R1, c) && shown {
				sh.buttons[[2]int{on.Ref.R1, c}] = chosen
			}
		}
		if on.Active() {
			sh.filtered = append(sh.filtered, on.Rows())
		}
	}

	// Banding and other conditional fills of the form sheets writes.
	sh.banding(f, rules)
	for r := sh.rg.R1; r <= sh.rg.R2; r++ {
		if !auto[r-sh.rg.R1] {
			continue
		}
		need := heights[r-sh.rg.R1]
		for c := sh.rg.C1; c <= sh.rg.C2; c++ {
			ce := sh.cells[[2]int{r, c}]
			if ce == nil || ce.covered || ce.look == nil || ce.text == "" || ce.span.Rows() > 1 {
				continue
			}
			lines := 1
			if ce.look.wrap {
				w := sh.edgeX(c+max(ce.span.Cols(), 1)) - sh.colX[c-sh.rg.C1] - 2*padX
				lines = len(wrapText(ce.text, ce.look, w))
			}
			need = max(need, rowFit(ce.look, lines))
		}
		heights[r-sh.rg.R1] = need
	}
	sh.rowY = []int{0}
	for _, h := range heights {
		sh.rowY = append(sh.rowY, sh.rowY[len(sh.rowY)-1]+h)
	}

	// Charts, placed by their anchor cells.
	for _, c := range gs.Charts {
		r, col, ok := grid.ParseCell(c.Anchor)
		if !ok || !sh.rg.Contains(r, col) {
			continue
		}
		x, y := sh.colX[col-sh.rg.C1]+c.InAnchor[0], sh.rowY[r-sh.rg.R1]+c.InAnchor[1]
		w, h := c.Width, c.Height
		if tr, tc, ok := grid.ParseCell(c.To); ok {
			w = sh.edgeX(tc) + c.InTo[0] - x
			h = sh.edgeY(tr) + c.InTo[1] - y
		}
		if w <= 0 || h <= 0 {
			w, h = 480, 288
		}
		sh.charts = append(sh.charts, placedChart{x: x, y: y, w: w, h: h, chart: c})
	}
	pictures := xlsx.Pictures(part, gs.Name, sh.rg)
	pictures.InCells = sh.cellPictures(pictures.InCells)
	sh.notePictures(pictures)
	if bytes.Contains(data, []byte("charts/chartEx")) {
		if files, err := xlsx.OpenChartFiles(data); err == nil {
			if n := files.Newer(gs.Name); n > 0 {
				sh.missing = append(sh.missing, fmt.Sprintf("%d charts of the kinds Excel 2016 brought (waterfall, treemap, histogram, …)", n))
			}
		}
	}
	return sh, nil
}

// resolve reads a range reference (Sheet!$B$2:$B$9) from the workbook.
func (sh *sheet) resolve(ref string) (*grid.Sheet, grid.Range, bool) {
	r, err := grid.ParseRef(ref, nil)
	if err != nil || r.Range == nil {
		return nil, grid.Range{}, false
	}
	s := sh.wb.Sheet(r.Sheet)
	if r.Sheet == "" {
		s = sh.wb.Sheet(sh.name)
	}
	if s == nil {
		return nil, grid.Range{}, false
	}
	return s, *r.Range, true
}

// openSheet opens a workbook to draw a sheet of it, and reads that sheet:
// what excelize answers later of one it cannot read is nothing, a blank
// picture. It asks for a row's height, which needs the sheet and no more: for a
// cell excelize also reads every merge and the cell's text, and one of those
// being wrong is no reason not to draw the rest.
func openSheet(data []byte, sheet string) (*excelize.File, error) {
	f, err := xlsx.OpenExcelize(data)
	if err != nil {
		return nil, err
	}
	if _, err := f.GetRowHeight(sheet, 1); err != nil {
		f.Close()
		return nil, fmt.Errorf("sheet %q cannot be drawn: %w", sheet, err)
	}
	return f, nil
}

func (sh *sheet) cell(r, c int) *cell {
	k := [2]int{r, c}
	if sh.cells[k] == nil {
		sh.cells[k] = &cell{}
	}
	return sh.cells[k]
}

// edgeX is the left edge of column c, extrapolating past the drawn range.
// continuous returns the last column a centre-across-selection cell
// spans: the empty cells after it that are set the same way.
func (sh *sheet) continuous(r, c int) int {
	if ce := sh.cells[[2]int{r, c}]; ce == nil || ce.span.Cols() > 1 {
		return c
	}
	for c+1 <= sh.rg.C2 {
		n := sh.cells[[2]int{r, c + 1}]
		if n == nil || n.covered || n.text != "" || n.look == nil || n.look.halign != "centerContinuous" {
			break
		}
		c++
	}
	return c
}

func (sh *sheet) edgeX(c int) int {
	i := c - sh.rg.C1
	if i < len(sh.colX) {
		return sh.colX[max(i, 0)]
	}
	return sh.colX[len(sh.colX)-1] + (i-len(sh.colX)+1)*64
}

func (sh *sheet) edgeY(r int) int {
	i := r - sh.rg.R1
	if i < len(sh.rowY) {
		return sh.rowY[max(i, 0)]
	}
	return sh.rowY[len(sh.rowY)-1] + (i-len(sh.rowY)+1)*20
}

var bandRule = regexp.MustCompile(`^MOD\(ROW\(\)(?:-(\d+))?,2\)=([01])$`)

// banding applies conditional fills that alternate rows, which is how
// sheets bands tables. Other conditional formats are listed as not drawn.
func (sh *sheet) banding(f *excelize.File, rules []xlsx.CondRule) {
	other := false
	for _, rule := range rules {
		var m []string
		if rule.Type == "expression" && len(rule.Formulas) == 1 {
			m = bandRule.FindStringSubmatch(strings.ReplaceAll(rule.Formulas[0], " ", ""))
		}
		if m == nil || rule.Dxf < 0 {
			other = true
			continue
		}
		st, err := f.GetConditionalStyle(rule.Dxf)
		if err != nil || len(st.Fill.Color) == 0 {
			continue
		}
		fill, ok := hexColor(st.Fill.Color[0])
		if !ok {
			continue
		}
		k, _ := strconv.Atoi(m[1])
		want, _ := strconv.Atoi(m[2])
		for _, part := range strings.Fields(rule.Range) {
			rg, err := grid.ParseRange(part)
			if err != nil {
				continue
			}
			for r := max(rg.R1, sh.rg.R1); r <= min(rg.R2, sh.rg.R2); r++ {
				if ((r-k)%2+2)%2 != want {
					continue
				}
				for c := max(rg.C1, sh.rg.C1); c <= min(rg.C2, sh.rg.C2); c++ {
					ce := sh.cell(r, c)
					lk := *defaultLook
					if ce.look != nil {
						lk = *ce.look
					}
					fc := fill
					lk.fill = &fc
					ce.look = &lk
				}
			}
		}
	}
	if other {
		sh.missing = append(sh.missing, "conditional formats other than banding")
	}
}

// lookOf turns an excelize style into what drawing needs.
func lookOf(f *excelize.File, id int, name string, note func(string, string)) *look {
	st, err := xlsx.CellStyle(f, id)
	if err != nil || st == nil {
		return defaultLook
	}
	if st.Alignment != nil && st.Alignment.TextRotation != 0 {
		note("text rotation", name)
	}
	if st.Fill.Type == "pattern" && st.Fill.Pattern > 1 {
		note("pattern fills", name)
	}
	if st.Fill.Type == "gradient" {
		note("gradient fills", name)
	}
	code, _ := grid.BuiltinFormatCode(st.NumFmt)
	if st.CustomNumFmt != nil {
		code = *st.CustomNumFmt
	}
	if colour := formatColour(code); colour != "" {
		note("number format colours", colour+" in "+name)
	}
	if id == 0 {
		return defaultLook
	}
	lk := &look{size: 11, ink: color.RGBA{0, 0, 0, 255}}
	if st.Font != nil {
		lk.bold, lk.italic = st.Font.Bold, st.Font.Italic
		lk.underline, lk.strike = st.Font.Underline != "" && st.Font.Underline != "none", st.Font.Strike
		if st.Font.Size > 0 {
			lk.size = st.Font.Size
		}
		ink := st.Font.Color
		if st.Font.ColorTheme != nil {
			ink = excelize.ThemeColor(f.GetBaseColor("", 0, st.Font.ColorTheme), st.Font.ColorTint)
		}
		if c, ok := hexColor(ink); ok {
			lk.ink = c
		}
	}
	if st.Fill.Type == "pattern" && st.Fill.Pattern == 1 && len(st.Fill.Color) > 0 {
		if c, ok := hexColor(st.Fill.Color[0]); ok {
			lk.fill = &c
		}
	}
	for _, b := range st.Border {
		i := map[string]int{"left": 0, "top": 1, "right": 2, "bottom": 3}[b.Type]
		if b.Type != "left" && b.Type != "top" && b.Type != "right" && b.Type != "bottom" {
			continue
		}
		w := 1
		if b.Style == 2 || b.Style == 5 || b.Style == 8 {
			w = 2
		}
		if b.Style == 6 {
			w = 3 // double
		}
		c, ok := hexColor(b.Color)
		if !ok {
			c = color.RGBA{0, 0, 0, 255}
		}
		if b.Style > 0 {
			lk.borders[i] = border{width: w, color: c}
		}
	}
	if st.Alignment != nil {
		lk.halign = st.Alignment.Horizontal
		lk.valign = st.Alignment.Vertical
		lk.wrap = st.Alignment.WrapText
	}
	return lk
}

func hexColor(s string) (color.RGBA, bool) {
	s = strings.TrimPrefix(s, "#")
	if len(s) == 8 {
		s = s[2:]
	}
	if len(s) != 6 {
		return color.RGBA{}, false
	}
	v, err := strconv.ParseUint(s, 16, 32)
	if err != nil {
		return color.RGBA{}, false
	}
	return color.RGBA{uint8(v >> 16), uint8(v >> 8), uint8(v), 255}, true
}

// underFilter tells whether a filter in use is over a row, whose number Excel
// shows blue.
func (sh *sheet) underFilter(row int) bool {
	return slices.ContainsFunc(sh.filtered, func(r grid.Range) bool { return row >= r.R1 && row <= r.R2 })
}
