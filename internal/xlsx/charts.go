package xlsx

import (
	"encoding/xml"
	"io"
	"path"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// charts reads the charts drawn on a worksheet: its drawing part says
// where each chart is anchored, and each chart part what it plots. Parts
// that cannot be read are skipped: charts are reported, not edited, here.
func (p *pkg) charts(drawingPart string) []grid.Chart {
	dir := path.Dir(drawingPart)
	rels, err := p.rels(path.Join(dir, "_rels", path.Base(drawingPart)+".rels"), dir)
	if err != nil {
		return nil
	}
	target := map[string]string{}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/chart") {
			target[r.ID] = r.Target
		}
	}
	r, err := p.open(drawingPart)
	if err != nil {
		return nil
	}
	defer r.Close()
	dec := xml.NewDecoder(r)
	var out []grid.Chart
	var in, col, row, toCol, toRow string // in: element whose text we collect
	var off [4]string                     // how far into its cells the anchor starts and ends
	var cx, cy int
	house := false
	inFrom, inTo := false, false
	for {
		tok, err := dec.RawToken()
		if err != nil {
			break
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "from":
				inFrom = true
			case "to":
				inTo = true
			case "col", "row":
				switch {
				case inFrom:
					in = t.Name.Local
				case inTo:
					in = "to" + t.Name.Local
				}
			case "colOff", "rowOff":
				if inFrom || inTo {
					in = t.Name.Local
				}
			case "ext":
				if v, err := strconv.Atoi(attr(t, "cx")); err == nil && cx == 0 { // the anchor's, not the frame's in it
					cx = v
				}
				if v, err := strconv.Atoi(attr(t, "cy")); err == nil && cy == 0 {
					cy = v
				}
			case "twoCellAnchor", "oneCellAnchor", "absoluteAnchor":
				col, row, toCol, toRow, cx, cy, house = "", "", "", "", 0, 0, false
				off = [4]string{}
			case "cNvPr":
				house = house || strings.HasPrefix(attr(t, "name"), "sheets chart ")
			case "chart":
				id := attr(t, "id")
				part, ok := target[id]
				if !ok {
					continue
				}
				c := p.chart(part)
				if house { // drawn with what stands out last: told in the table's order
					slices.SortStableFunc(c.Series, func(a, b grid.ChartSeries) int { return a.Index - b.Index })
				}
				ci, err1 := strconv.Atoi(col)
				ri, err2 := strconv.Atoi(row)
				if err1 == nil && err2 == nil {
					c.Anchor = grid.CellName(ri+1, ci+1)
				}
				if tc, err1 := strconv.Atoi(toCol); err1 == nil {
					if tr, err2 := strconv.Atoi(toRow); err2 == nil {
						c.To = grid.CellName(tr+1, tc+1)
					}
				}
				const emuPerPixel = 9525
				c.Width, c.Height = cx/emuPerPixel, cy/emuPerPixel
				c.Part = part
				for i, at := range []*int{&c.InAnchor[0], &c.InAnchor[1], &c.InTo[0], &c.InTo[1]} {
					if v, err := strconv.Atoi(off[i]); err == nil {
						*at = v / emuPerPixel
					}
				}
				out = append(out, c)
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "from":
				inFrom = false
			case "to":
				inTo = false
			}
			in = ""
		case xml.CharData:
			switch in {
			case "col":
				col += strings.TrimSpace(string(t))
			case "row":
				row += strings.TrimSpace(string(t))
			case "tocol":
				toCol += strings.TrimSpace(string(t))
			case "torow":
				toRow += strings.TrimSpace(string(t))
			case "colOff", "rowOff":
				i := 0
				if in == "rowOff" {
					i = 1
				}
				if inTo {
					i += 2
				}
				off[i] += strings.TrimSpace(string(t))
			}
		}
	}
	return out
}

// chart reads one chart part.
func (p *pkg) chart(part string) grid.Chart {
	c := grid.Chart{}
	visibilitySet := false
	r, err := p.open(part)
	if err != nil {
		return c
	}
	defer r.Close()
	dec := xml.NewDecoder(r)
	var (
		types      []string
		paragraphs []titleLine
		inTitle    int
		inText     bool
		ser        *grid.ChartSeries
		field      string // tx, cat, val (or xVal, yVal) while inside a series
		inF        bool
		f          strings.Builder
		barDir     string
		grouping   string
		inPlotArea bool
		inDPt      bool
		point      int    // which of the series it is
		current    string // plot type of the series being read
		inLn       int    // inside a line's properties
		skip       int    // inside a marker or data labels
		pointSet   bool   // the current data point's fill was read
		fillColor  string
		lineColor  string
		dotColor   string // of a series of points without a line, the only one it shows
		inDot      bool
		noLine     bool
		inValAx    bool
		inCatAx    bool
		inLegend   bool
	)
	for {
		tok, err := dec.RawToken()
		if err == io.EOF || err != nil {
			break
		}
		switch t := tok.(type) {
		case xml.StartElement:
			name := t.Name.Local
			switch {
			case name == "plotArea":
				inPlotArea = true
			case name == "plotVisOnly" && !inPlotArea:
				visibilitySet = true
				v := attr(t, "val")
				c.VisibleOnly = v == "" || v == "1" || v == "true"
			case name == "title" && ser == nil && !inPlotArea:
				inTitle++ // the chart's title; axis titles live in the plot area
			case name == "t" && inTitle > 0:
				inText = true
			case name == "p" && inTitle > 0:
				paragraphs = append(paragraphs, titleLine{})
			case name == "rPr" && inTitle > 0 && len(paragraphs) > 0:
				l := &paragraphs[len(paragraphs)-1]
				l.size, _ = strconv.Atoi(attr(t, "sz"))
				b := attr(t, "b")
				l.bold = b == "1" || b == "true"
			case name == "idx" && ser != nil && field == "" && skip == 0 && !inDPt:
				ser.Index, _ = strconv.Atoi(attr(t, "val"))
			case name == "idx" && inDPt:
				point, _ = strconv.Atoi(attr(t, "val"))
			case inPlotArea && strings.HasSuffix(name, "Chart") && name != "chart":
				types = append(types, chartKind(name))
				current = chartKind(name)
			case name == "barDir":
				barDir = attr(t, "val")
			case name == "grouping":
				grouping = attr(t, "val")
			case name == "ser":
				ser = &grid.ChartSeries{Kind: current}
			case ser != nil && (name == "tx" || name == "cat" || name == "val" || name == "xVal" || name == "yVal"):
				field = name
			case ser != nil && name == "f":
				inF = true
				f.Reset()
			case ser != nil && name == "dPt":
				inDPt, pointSet, point = true, false, 0
			case ser != nil && name == "ln":
				inLn++
			case ser != nil && (name == "marker" || name == "dLbls"):
				skip++ // marker and label colours are not the series colour
				inDot = name == "marker"
			case ser != nil && name == "noFill" && inLn > 0 && skip == 0 && !inDPt:
				noLine = true
			case ser != nil && name == "srgbClr" && inDot && inLn == 0 && !inDPt && dotColor == "":
				dotColor = strings.ToUpper(attr(t, "val"))
			case ser != nil && name == "srgbClr" && field == "" && skip == 0:
				// A shape's colour is its fill; a line series has only a line.
				val := strings.ToUpper(attr(t, "val"))
				switch {
				case inDPt && inLn == 0 && !pointSet:
					if pointSet = true; point >= 0 && point < grid.MaxRows {
						for len(ser.PointColors) <= point {
							ser.PointColors = append(ser.PointColors, "")
						}
						ser.PointColors[point] = val
					}
				case !inDPt && inLn == 0:
					fillColor = val
				case !inDPt && inLn > 0 && lineColor == "":
					lineColor = val
				}
			case name == "valAx":
				inValAx = true
			case name == "catAx" || name == "dateAx":
				inCatAx = true
			case name == "orientation" && inCatAx:
				c.Reversed = attr(t, "val") == "maxMin"
			case name == "numFmt" && inValAx && c.ValueFormat == "":
				c.ValueFormat = attr(t, "formatCode")
			case name == "crosses" && inValAx:
				c.CrossesMax = attr(t, "val") == "max"
			case name == "legend":
				inLegend = true
				c.Legend = "r" // Excel's default position
			case name == "legendPos" && inLegend:
				c.Legend = attr(t, "val")
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "title":
				if ser == nil && !inPlotArea && inTitle > 0 {
					inTitle--
				}
			case "t":
				inText = false
			case "f":
				if inF && ser != nil {
					switch field {
					case "tx":
						ser.Name = f.String()
					case "cat", "xVal":
						ser.Categories = f.String()
					case "val", "yVal":
						ser.Values = f.String()
					}
				}
				inF = false
			case "tx", "cat", "val", "xVal", "yVal":
				field = ""
			case "ser":
				if ser != nil {
					ser.Color = fillColor
					if ser.Color == "" {
						ser.Color = lineColor
					}
					if ser.Color == "" && noLine {
						ser.Color = dotColor
					}
					if isHelper(ser.Values) {
						c.Helpers = append(c.Helpers, *ser)
					} else {
						c.Series = append(c.Series, *ser)
					}
				}
				ser, fillColor, lineColor, dotColor, noLine = nil, "", "", "", false
			case "ln":
				if ser != nil && inLn > 0 {
					inLn--
				}
			case "marker", "dLbls":
				if ser != nil && skip > 0 {
					skip--
					inDot = false
				}
			case "plotArea":
				inPlotArea = false
			case "dPt":
				inDPt = false
			case "valAx":
				inValAx = false
			case "catAx", "dateAx":
				inCatAx = false
			case "legend":
				inLegend = false
			}
		case xml.CharData:
			switch {
			case inF:
				f.Write(t)
			case inText:
				if len(paragraphs) == 0 {
					paragraphs = append(paragraphs, titleLine{})
				}
				paragraphs[len(paragraphs)-1].text += string(t)
			}
		}
	}
	for i, k := range types {
		if k == "bar" && barDir == "col" {
			k = "column"
		}
		if (k == "bar" || k == "column" || k == "line" || k == "area") && (grouping == "stacked" || grouping == "percentStacked") {
			k = map[string]string{"stacked": "stacked ", "percentStacked": "100% stacked "}[grouping] + k
		}
		types[i] = k
	}
	for i := range c.Series {
		if c.Series[i].Kind == "bar" && barDir == "col" {
			c.Series[i].Kind = "column"
		}
	}
	p.fixed(part, &c)
	// A line on the same data as an area is the area's edge (sheets draws
	// areas so): an area chart, not an area and a line.
	lines := false
	for i := range c.Series {
		s := &c.Series[i]
		for _, a := range c.Series {
			if s.Kind == "line" && a.Kind == "area" && a.Values == s.Values && a.Categories == s.Categories && s.Fixed.None() {
				s.Outline = true
			}
		}
		lines = lines || s.Kind == "line" && !s.Outline
	}
	if !lines {
		kept := types[:0]
		for _, k := range types {
			if k != "line" || len(types) == 1 {
				kept = append(kept, k)
			}
		}
		types = kept
	}
	// Two groups of one kind (a plan behind its outcome, a cover over a slice)
	// are one kind to whoever reads the list.
	var kinds []string
	for _, k := range types {
		if !slices.Contains(kinds, k) {
			kinds = append(kinds, k)
		}
	}
	c.Type = strings.Join(kinds, "+")
	c.Title, c.Under = titleOf(paragraphs)
	if !visibilitySet {
		// As in render.readChartBook: Excel takes an omitted flag for
		// yes, except in a file that says it is Excel 2007's.
		var app struct {
			Version string `xml:"AppVersion"`
		}
		_ = p.decode("docProps/app.xml", &app)
		c.VisibleOnly = !strings.HasPrefix(strings.TrimSpace(app.Version), "12.")
	}
	return c
}

type titleLine struct {
	text string
	size int
	bold bool
}

// titleOf joins the lines of a title; those after a bold one that are neither
// bold nor as large are the line under it.
func titleOf(lines []titleLine) (title, under string) {
	for i, l := range lines {
		if t := strings.TrimSpace(l.text); t != "" {
			if i > 0 && lines[0].bold && !l.bold && l.size > 0 && l.size < lines[0].size {
				under = strings.TrimSpace(under + " " + t)
			} else {
				title = strings.TrimSpace(title + " " + t)
			}
		}
	}
	return title, under
}

// chartKind names a plot type element: barChart, line3DChart, ...
func chartKind(element string) string {
	k := strings.TrimSuffix(element, "Chart")
	k = strings.TrimSuffix(k, "3D")
	switch k {
	case "ofPie":
		return "pie"
	}
	return k
}

// isHelper tells whether a series is one sheets draws for a chart's looks,
// over a hidden name: a line's end, the bar that stands out.
func isHelper(ref string) bool {
	i := strings.LastIndexByte(ref, '!')
	return strings.HasPrefix(ref[i+1:], recordPrefix+"chart")
}

// ChartFiles are the parts of a file its charts are drawn from, beside the
// cells.
type ChartFiles struct {
	Workbook []byte // holds the names charts are drawn over
	Theme    []byte // nil where the file has none
	App      []byte // docProps/app.xml, nil where the file has none
	p        *pkg
}

// OpenChartFiles gives the parts of a file its charts are drawn from.
func OpenChartFiles(data []byte) (*ChartFiles, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	wb, relsPath, _, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	c := &ChartFiles{p: p}
	if c.Workbook, err = p.raw(wb); err != nil {
		return nil, err
	}
	if rels, err := p.rels(relsPath, path.Dir(wb)); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/theme") {
				c.Theme, _ = p.raw(r.Target)
			}
		}
	}
	c.App, _ = p.raw("docProps/app.xml")
	return c, nil
}

// Part gives a chart's part (grid.Chart.Part).
func (c *ChartFiles) Part(name string) ([]byte, error) { return c.p.raw(name) }

// Newer counts the charts of a sheet that are of the kinds Excel 2016 brought
// (waterfall, treemap, …), which are parts of another sort: charts leaves
// them out.
func (c *ChartFiles) Newer(sheet string) int {
	of := func(part, kind string) (out []string) {
		dir := path.Dir(part)
		rels, _ := c.p.rels(path.Join(dir, "_rels", path.Base(part)+".rels"), dir)
		for _, r := range rels {
			if strings.HasSuffix(r.Type, kind) {
				out = append(out, r.Target)
			}
		}
		return out
	}
	n := 0
	for name, part := range c.p.drawnSheets() {
		if !strings.EqualFold(name, sheet) {
			continue
		}
		for _, drawing := range of(part, "/drawing") {
			n += len(of(drawing, "/chartEx"))
		}
	}
	return n
}
