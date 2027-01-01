package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"io"
	"path"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// What a workbook carries besides its cells, for telling what a change
// lost (sheets check --against): charts, data validations, conditional
// formats, shapes, pictures, defined names and Excel tables.

// Feature is one thing a workbook carries besides its cells.
type Feature struct {
	objectID string // match VML to a form control on the same sheet
	// Look describes visible settings. Detail compares what a name or a
	// short description cannot identify, such as image bytes and long text.
	Look    string `json:"-"`
	Detail  string `json:"-"`
	TextBox bool   `json:"-"`
	// SortedTo is the expected location after a known permutation.
	SortedTo string `json:"-"`

	// Kind is chart, validation, conditional_format, shape, picture, name,
	// table, or one of those of features_more.go.
	Kind string `json:"kind"`
	// Sheet is the sheet it is on; for a name, the sheet it is scoped to
	// ("" for the workbook).
	Sheet string `json:"sheet,omitempty"`
	// Where is the range it covers (validations, conditional formats,
	// tables), the cell its top-left corner is anchored to (charts,
	// shapes, pictures), or the name.
	Where string `json:"where"`
	// What says what it is: "list validation", "column chart", the name
	// of a shape.
	What string `json:"what,omitempty"`
	// Chartsheet: it is on a chart sheet (a sheet that is one chart), which
	// has no cells and no anchor.
	Chartsheet bool `json:"chart_sheet,omitempty"`
	// Type is the kind of rule or chart the file names: a validation's type
	// (whole, list, custom), a conditional format's (cellIs, expression),
	// a chart's (column, stacked column).
	Type string `json:"type,omitempty"`
	// Rule is what a validation or conditional format says, as written:
	// its operator and formulas, joined by "|" (a text it matches, a rank
	// it keeps); for a table, its column names, joined by "|".
	Rule string `json:"rule,omitempty"`
	// Series are a chart's data, one reference to the values of each
	// series (Data!$B$2:$B$6), or what a sparkline draws or a shape shows.
	Series []string `json:"series,omitempty"`
	// Labels are the names and categories of a chart's series.
	Labels []string `json:"-"`
	// Fixed: a drawing told not to move with the cells under it.
	Fixed bool `json:"-"`
	// Grouped: one of a group of drawings, which sheets does not take apart.
	Grouped bool `json:"-"`
	// Broke is how many of its references a replay of the edits left as
	// #REF! (see check --against), which it did not have as opened.
	Broke int `json:"-"`
	// Filter is what a table's own filter is, as What is a sheet's, over FilterAt; "" for
	// a table without one.
	Filter, FilterAt string `json:"-"`
}

// Feature kinds.
const (
	FeatureChart      = "chart"
	FeatureValidation = "validation"
	FeatureCond       = "conditional_format"
	FeatureShape      = "shape"
	FeaturePicture    = "picture"
	FeatureName       = "name"
	FeatureTable      = "table"
)

var (
	// A rule's element: its attributes, and what it holds (empty when it is
	// closed on itself).
	validationEl  = regexp.MustCompile(`(?s)<(?:x:)?dataValidation\b([^>]*?)(?:/>|>(.*?)</(?:x:)?dataValidation>)`)
	x14Validation = regexp.MustCompile(`(?s)<x14:dataValidation\b([^>]*)>(.*?)</x14:dataValidation>`)
	condTag       = regexp.MustCompile(`(?s)<(?:x:)?conditionalFormatting\b([^>]*)>(.*?)</(?:x:)?conditionalFormatting>`)
	cfRuleEl      = regexp.MustCompile(`(?s)<(?:x:)?cfRule\b([^>]*?)(?:/>|>(.*?)</(?:x:)?cfRule>)`)
	x14CfRule     = regexp.MustCompile(`(?s)<x14:cfRule\b([^>]*?)(?:/>|>(.*?)</x14:cfRule>)`)
	x14RuleID     = regexp.MustCompile(`<x14:id>([^<]*)</x14:id>`)
	attrRe        = regexp.MustCompile(`\b([\w:]+)="([^"]*)"`)
	// The formulas of a rule, in either namespace (an extension's are in
	// xm:f inside), and the tags among their text.
	ruleFormulaEl = regexp.MustCompile(`(?s)<(?:\w+:)?(formula[123]?|f)\b[^>]*>(.*?)</(?:\w+:)?(?:formula[123]?|f)>`)
	tagEl         = regexp.MustCompile(`<[^>]*>`)
	// A column of an Excel table.
	tableColumnTag = regexp.MustCompile(`<(?:\w+:)?tableColumn\b[^>]*>`)
)

// attrsOf reads the attributes of a start tag as written.
func attrsOf(tag string) map[string]string {
	out := map[string]string{}
	for _, m := range attrRe.FindAllStringSubmatch(tag, -1) {
		out[m[1]] = m[2]
	}
	return out
}

// Features lists what a workbook (an xlsx package held in memory)
// carries besides its cells, sheet by sheet in the workbook's order.
func Features(data []byte) ([]Feature, error) {
	fs, _, err := FeaturesWithin(data, -1)
	return fs, err
}

// FeaturesAndDimensions also gives each worksheet's declared range. It
// need not describe the data, but can still cover the cells just cleared.
func FeaturesAndDimensions(data []byte) ([]Feature, map[string]grid.Range, error) {
	dims := map[string]grid.Range{}
	fs, _, err := features(Unpack(data), -1, dims)
	return fs, dims, err
}

// FeaturesWithin is Features for a workbook that may hold too many rules
// to read quickly (a validation or conditional format for each cell:
// tens of thousands of them): when it holds more than maxRules (a
// negative maxRules: no bound) it leaves the rules out and says how many
// there are; the rest (charts, shapes, pictures, names, tables) is
// listed as ever.
func FeaturesWithin(data []byte, maxRules int) ([]Feature, int, error) {
	return Unpack(data).FeaturesWithin(maxRules)
}

func featuresWithin(u *Unpacked, maxRules int) ([]Feature, int, error) {
	fs, n, err := features(u, maxRules, nil)
	if maxRules >= 0 && n > maxRules {
		kept := fs[:0]
		for _, f := range fs {
			if f.Kind != FeatureValidation && f.Kind != FeatureCond {
				kept = append(kept, f)
			}
		}
		return kept, n, err
	}
	return fs, 0, err
}

// features lists them, and counts the rules the sheets hold (the rules
// are read until there are more than maxRules).
func features(u *Unpacked, maxRules int, dims map[string]grid.Range) ([]Feature, int, error) {
	data := u.data
	if bytes.HasPrefix(data, oleMagic) {
		return nil, 0, errCompound
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, 0, fmt.Errorf("not an xlsx file: %w", err)
	}
	p := &pkg{files: map[string]*zip.File{}, shared: u}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	wbPath := "xl/workbook.xml"
	if rels, err := p.rels("_rels/.rels", ""); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/officeDocument") {
				wbPath = r.Target
			}
		}
	}
	var wbx xWorkbook
	if err := p.decode(wbPath, &wbx); err != nil {
		return nil, 0, fmt.Errorf("reading workbook: %w", err)
	}
	wbDir := path.Dir(wbPath)
	rels, err := p.rels(path.Join(wbDir, "_rels", path.Base(wbPath)+".rels"), wbDir)
	if err != nil {
		return nil, 0, fmt.Errorf("reading workbook relationships: %w", err)
	}
	relByID := map[string]xRel{}
	for _, r := range rels {
		relByID[r.ID] = r
	}
	out := p.workbookFeatures(rels)
	people := p.people(rels)
	rich, boxes := p.richCells(rels), p.checkStyles(rels)
	var looks []string
	total := 0
	for _, s := range wbx.Sheets {
		rel, ok := relByID[s.relID()]
		if ok && strings.HasSuffix(rel.Type, "/chartsheet") {
			// A sheet that is one chart: sheets does not read it as a sheet,
			// but losing it loses the chart.
			if drawing := p.sheetParts(rel.Target).drawing; drawing != "" {
				for _, f := range p.drawn(s.Name, drawing) {
					f.Chartsheet = true
					out = append(out, f)
				}
			}
			continue
		}
		if !ok || !strings.HasSuffix(rel.Type, "/worksheet") {
			continue
		}
		b, err := p.readSized(rel.Target)
		if err != nil {
			return nil, 0, fmt.Errorf("reading sheet %q: %w", s.Name, err)
		}
		head, tail := outsideCells(b)
		if dims != nil {
			if ref, ok := plainAttr(dimensionEl.Find(head), "ref"); ok {
				dims[s.Name], _ = grid.ParseRange(string(ref))
			}
		}
		if maxRules >= 0 {
			total += countRules(head) + countRules(tail)
		}
		outside := append(append(make([]byte, 0, len(head)+len(tail)), head...), usualPrefixes(startOf(head), tail)...)
		if maxRules < 0 || total <= maxRules {
			if looks == nil && bytes.Contains(outside, []byte("dxfId")) {
				looks = p.differentialLooks(rels)
			}
			out = append(out, sheetRules(s.Name, outside, looks)...)
		}
		parts := p.sheetParts(rel.Target)
		cells, err := p.cellFeatures(s.Name, rel.Target, rich, boxes)
		if err != nil {
			return nil, 0, err
		}
		out = append(out, cells...)
		extra := p.moreFeatures(s.Name, outside, parts, people)
		if bytes.Contains(outside, []byte("legacyDrawing")) {
			extra = p.legacyFeatures(s.Name, rel.Target, extra)
		}
		for _, m := range mergedTag.FindAll(outside, -1) {
			if ref, ok := tagAttr(m, "ref"); ok {
				out = append(out, Feature{Kind: FeatureMerge, Sheet: s.Name, Where: ref, What: "merged cells"})
			}
		}
		if parts.drawing != "" || len(parts.controls) > 0 {
			var drawn []Feature
			if parts.drawing != "" {
				drawn = p.drawn(s.Name, parts.drawing)
			}
			extra = p.linkControls(s.Name, append(extra, drawn...), outside, parts)
		}
		out = append(out, extra...)
		for _, t := range parts.tables {
			f := Feature{Kind: FeatureTable, Sheet: s.Name, Where: t.ref.String(), What: t.name, Rule: strings.Join(tableColumns(t.xml), "|")}
			f.FilterAt, f.Filter = filterWhat(string(t.xml))
			out = append(out, f)
		}
	}
	for _, n := range wbx.Names {
		if strings.HasPrefix(n.Name, "_xlnm.") || strings.HasPrefix(n.Name, recordPrefix) {
			continue
		}
		f := Feature{Kind: FeatureName, Where: n.Name, What: formula.Shown(strings.TrimSpace(n.Ref))}
		if n.LocalSheetID != "" {
			i, err := strconv.Atoi(n.LocalSheetID)
			if err != nil || i < 0 || i >= len(wbx.Sheets) {
				continue // the reader reports the damage, never a workbook-wide name
			}
			f.Sheet = wbx.Sheets[i].Name
		}
		out = append(out, f)
	}
	return out, total, nil
}

// sheetRules lists a sheet's data validations and conditional formats,
// those in Excel 2010's extension list too (where Excel keeps a list read
// from another sheet, and the parts of a rule older Excel cannot show).
func sheetRules(sheet string, outside []byte, looks []string) []Feature {
	s := string(outside)
	var out []Feature
	for _, m := range validationEl.FindAllStringSubmatch(s, -1) {
		a := attrsOf("<v " + m[1] + ">")
		out = append(out, Feature{Kind: FeatureValidation, Sheet: sheet, Where: a["sqref"], What: validationWhat(a["type"]),
			Type: a["type"], Look: validationLook(a), Rule: validationRule(a, m[2])})
	}
	for _, m := range x14Validation.FindAllStringSubmatch(s, -1) {
		a := attrsOf("<v " + m[1] + ">")
		where := ""
		if sq := x14Sqref.FindStringSubmatch(m[2]); sq != nil {
			where = strings.TrimSpace(sq[1])
		}
		out = append(out, Feature{Kind: FeatureValidation, Sheet: sheet, Where: where, What: validationWhat(a["type"]),
			Type: a["type"], Look: validationLook(a), Rule: validationRule(a, m[2])})
	}
	// A rule of Excel 2010's list that one of the main list points to
	// (x14:id) is part of that rule, not one of its own.
	linked := map[string]int{}
	for _, m := range condTag.FindAllStringSubmatch(s, -1) {
		a := attrsOf("<c " + m[1] + ">")
		for _, rule := range cfRuleEl.FindAllStringSubmatch(m[2], -1) {
			ra := attrsOf("<r " + rule[1] + ">")
			out = append(out, Feature{Kind: FeatureCond, Sheet: sheet, Where: a["sqref"], What: condWhat(ra["type"]),
				Type: ra["type"], Detail: ruleDetail(ra, rule[2], looks), Rule: condRule(ra, rule[2])})
			for _, id := range x14RuleID.FindAllStringSubmatch(rule[2], -1) {
				linked[strings.TrimSpace(id[1])] = len(out) - 1
			}
		}
	}
	for _, blk := range x14Block.FindAllString(s, -1) {
		where := ""
		if sq := x14Sqref.FindStringSubmatch(blk); sq != nil {
			where = strings.TrimSpace(sq[1])
		}
		for _, rule := range x14CfRule.FindAllStringSubmatch(blk, -1) {
			a := attrsOf("<r " + rule[1] + ">")
			if i, ok := linked[a["id"]]; ok {
				out[i].Detail += ruleDetail(a, rule[2], looks)
				continue
			}
			out = append(out, Feature{Kind: FeatureCond, Sheet: sheet, Where: where, What: condWhat(a["type"]),
				Type: a["type"], Detail: ruleDetail(a, rule[2], looks), Rule: condRule(a, rule[2])})
		}
	}
	return out
}

var (
	validationStart = []byte("dataValidation ")
	cfRuleStart     = []byte("cfRule ")
)

// countRules counts the validations and conditional format rules in a
// sheet's XML (without its cells): a count, with no reading of them. The
// name of an element with attributes, in any namespace: not the list of
// validations (dataValidations), nor an end tag. One with its attributes
// on lines of their own is not counted: it is read, not skipped.
func countRules(outside []byte) int {
	return bytes.Count(outside, validationStart) + bytes.Count(outside, cfRuleStart)
}

// outsideCells is a sheet's XML without its cells: what comes before them
// and what after. Validations and conditional formats come after them, and
// no cell can hold a tag (its text is escaped), so the rules are looked
// for in the rest alone: through a sheet of 150,000 rows, the looking is
// what takes the time.
func outsideCells(b []byte) (head, tail []byte) {
	i := bytes.Index(b, []byte("sheetData"))
	if i > 0 { // a sheet of no cells
		if end := bytes.IndexByte(b[i:], '>'); end > 0 && b[i+end-1] == '/' {
			if lt := bytes.LastIndexByte(b[:i], '<'); lt >= 0 {
				return b[:lt], b[i+end+1:]
			}
		}
	}
	j := bytes.LastIndex(b, []byte("sheetData>"))
	if i < 0 || j <= i {
		return b, nil
	}
	lt := bytes.LastIndexByte(b[:i], '<')
	if lt < 0 {
		return b, nil
	}
	return b[:lt], b[j+len("sheetData>"):]
}

// readSized reads a part whole, in one allocation of the size it unpacks to.
func (p *pkg) readSized(name string) ([]byte, error) {
	if p.shared != nil {
		return p.shared.part(name, func() ([]byte, error) { return p.unpack(name) })
	}
	return p.unpack(name)
}

func (p *pkg) unpack(name string) ([]byte, error) {
	f := p.files[strings.ToLower(strings.TrimPrefix(name, "/"))]
	if f == nil {
		return p.read(name)
	}
	r, err := p.open(name)
	if err != nil {
		return nil, err
	}
	defer r.Close()
	buf := bytes.NewBuffer(make([]byte, 0, min(f.UncompressedSize64+bytes.MinRead, 1<<30)))
	_, err = buf.ReadFrom(r)
	return buf.Bytes(), err
}

// formulasOf reads the formulas a rule holds, in order, as written (without
// a leading =, tags and entities taken out).
func formulasOf(body string) []string {
	var out []string
	for _, m := range ruleFormulaEl.FindAllStringSubmatch(body, -1) {
		f := strings.TrimSpace(html.UnescapeString(tagEl.ReplaceAllString(m[2], "")))
		out = append(out, strings.TrimPrefix(f, "="))
	}
	return out
}

// validationRule is what a validation says: for a list or a formula of its
// own (custom) the formula; for the rest its operator (between, unless it
// names another) and the formulas that operator takes (one, or two for
// between and notBetween). LibreOffice writes a second formula, 0, where
// there is no use for one.
func validationRule(a map[string]string, body string) string {
	fs := formulasOf(body)
	switch a["type"] {
	case "list", "custom":
		return strings.Join(fs[:min(len(fs), 1)], "|")
	}
	op := a["operator"]
	if op == "" {
		op = "between"
	}
	if op != "between" && op != "notBetween" && len(fs) > 1 {
		fs = fs[:1]
	}
	return strings.Join(append([]string{op}, fs...), "|")
}

// condRule is what a conditional format's rule says: its operator, the text
// or rank it matches (named, when it has one) and its formulas. An attribute
// at its default (LibreOffice writes them all: rank="0", text="") is no part
// of it.
func condRule(a map[string]string, body string) string {
	var parts []string
	if a["operator"] != "" {
		parts = append(parts, a["operator"])
	}
	for _, k := range []string{"text", "timePeriod", "rank", "percent", "bottom"} {
		if v := a[k]; v != "" && v != "0" && v != "false" {
			parts = append(parts, k+"="+v)
		}
	}
	return strings.Join(append(parts, formulasOf(body)...), "|")
}

// tableColumns lists the column names of an Excel table's part, in order.
func tableColumns(data []byte) []string {
	var out []string
	for _, tag := range tableColumnTag.FindAll(data, -1) {
		out = append(out, html.UnescapeString(attrsOf(string(tag))["name"]))
	}
	return out
}

func validationWhat(typ string) string {
	switch typ {
	case "", "none":
		return "validation (any value, with a message)"
	case "textLength":
		return "text length validation"
	}
	return typ + " validation"
}

func condWhat(typ string) string {
	switch typ {
	case "cellIs":
		return "cell value rule"
	case "expression":
		return "formula rule"
	case "dataBar":
		return "data bar"
	case "colorScale":
		return "color scale"
	case "iconSet":
		return "icon set"
	case "":
		return "rule"
	}
	return typ + " rule"
}

// drawn lists the charts, shapes and pictures a sheet's drawing holds,
// each by the cell its top-left corner is anchored to.
func (p *pkg) drawn(sheet, drawingPart string) []Feature {
	charts := map[string][]grid.Chart{} // several may start in one cell
	for _, c := range p.charts(drawingPart) {
		charts[c.Anchor] = append(charts[c.Anchor], c)
	}
	b, err := p.readSized(drawingPart)
	if err != nil {
		return nil
	}
	dec := xml.NewDecoder(bytes.NewReader(b))
	var out []Feature
	// Each chart, shape or picture, those in a group too (at the group's
	// anchor).
	var (
		inFrom          bool
		in, col, row    string
		kind, name      string
		shows           string // the cell a shape's text is
		member, isChart bool
		depth, at       int
		fixed           bool // the anchor does not move with cells
	)
	grouped := false
	where := func() string {
		if ci, err1 := strconv.Atoi(col); err1 == nil {
			if ri, err2 := strconv.Atoi(row); err2 == nil {
				return grid.CellName(ri+1, ci+1)
			}
		}
		return ""
	}
	for {
		tok, err := dec.RawToken()
		if err != nil {
			break
		}
		switch t := tok.(type) {
		case xml.StartElement:
			depth++
			switch t.Name.Local {
			case "twoCellAnchor", "oneCellAnchor", "absoluteAnchor":
				col, row, member, grouped = "", "", false, false
				fixed = t.Name.Local == "absoluteAnchor" || attr(t, "editAs") == "absolute"
			case "grpSp":
				grouped = true
			case "from":
				inFrom = true
			case "col", "row":
				if inFrom {
					in = t.Name.Local
				}
			case "sp", "cxnSp", "pic", "graphicFrame", "contentPart":
				if !member {
					member, kind, name, isChart, at = true, t.Name.Local, "", false, depth
					shows = strings.TrimPrefix(attr(t, "textlink"), "=")
				}
			case "cNvPr":
				if member && name == "" {
					name = attr(t, "name")
				}
			case "chart":
				if member && kind == "graphicFrame" {
					isChart = true
				}
			}
		case xml.EndElement:
			if member && depth == at {
				member = false
				switch w := where(); {
				case isChart:
					var c grid.Chart
					if here := charts[w]; len(here) > 0 {
						c, charts[w] = here[0], here[1:]
					}
					what := "chart"
					if c.Type != "" {
						what = c.Type + " chart"
						if c.Title != "" {
							what += " " + strconv.Quote(c.Title)
						}
					}
					f := Feature{Kind: FeatureChart, Sheet: sheet, Where: w, What: what, Type: c.Type, Fixed: fixed, Grouped: grouped}
					for _, sr := range c.Shown().Series {
						f.Series = append(f.Series, sr.Values)
						f.Labels = append(f.Labels, sr.Name, sr.Categories)
					}
					out = append(out, f)
				case kind == "pic":
					out = append(out, Feature{Kind: FeaturePicture, Sheet: sheet, Where: w, What: name, Fixed: fixed})
				default:
					f := Feature{Kind: FeatureShape, Sheet: sheet, Where: w, What: name, Fixed: fixed}
					if shows != "" {
						f.Series = []string{shows}
					}
					out = append(out, f)
				}
			}
			depth--
			if t.Name.Local == "from" {
				inFrom = false
			}
			in = ""
		case xml.CharData:
			switch in {
			case "col":
				col += strings.TrimSpace(string(t))
			case "row":
				row += strings.TrimSpace(string(t))
			}
		}
	}
	if len(out) > 0 && (bytes.Contains(b, []byte("pic")) || bytes.Contains(b, []byte("sp"))) {
		p.drawnDetails(drawingPart, b, out)
	}
	return out
}

// SheetPictures are the pictures the renderer leaves out.
type SheetPictures struct {
	OverCells  []Feature
	InCells    []string
	Background bool
}

// Pictures looks only at the sheet to be drawn. A picture over the cells
// may reach into the range from outside it; one placed in a cell cannot.
func Pictures(data []byte, sheet string, rg grid.Range) (out SheetPictures) {
	p, err := packageOf(data)
	if err != nil {
		return out
	}
	wb, bookRels, parts, err := p.workbookParts()
	if err != nil || parts[sheet] == "" {
		return out
	}
	part := parts[sheet]
	rels, _ := p.rels(relsOf(part), path.Dir(part))
	var mayHaveBackground bool
	for _, r := range rels {
		switch {
		case strings.HasSuffix(r.Type, "/drawing"):
			for _, f := range p.drawn(sheet, r.Target) {
				if f.Kind == FeaturePicture {
					out.OverCells = append(out.OverCells, f)
				}
			}
		case strings.HasSuffix(r.Type, "/image"):
			mayHaveBackground = true
		}
	}
	rels, _ = p.rels(bookRels, path.Dir(wb))
	_, pictures := p.richValuesOf(rels)
	if !mayHaveBackground && len(pictures) == 0 {
		return out
	}
	// A sheet can name an image for other purposes than a background.
	// Look for the worksheet's picture element, not just the relationship.
	_ = p.readPart(part, func(x *scanner) error {
		out.InCells, out.Background = nil, false
		row, col := 0, 0 // the file may leave out row numbers and cell addresses
		for {
			err := x.next()
			if err == io.EOF {
				return nil
			}
			if err != nil {
				return err
			}
			x.match()
			if x.kind != startToken {
				continue
			}
			switch string(x.name) {
			case "picture":
				if x.depth == 2 {
					out.Background = true
				}
			case "row":
				if x.depth != 3 {
					continue
				}
				if row&255 == 0 {
					work.Poll()
				}
				row, col = row+1, 0
				if n := atoi(string(x.attr("r"))); n > 0 {
					row = n
				}
			case "c":
				if len(pictures) == 0 || x.depth != 4 || row < rg.R1 || row > rg.R2 {
					continue
				}
				col++
				if _, c, ok := grid.ParseCell(string(x.attr("r"))); ok {
					col = c
				}
				vm := x.attr("vm")
				if vm == nil || !rg.Contains(row, col) {
					continue
				}
				if n, err := strconv.Atoi(string(vm)); err == nil && pictures[n] {
					out.InCells = append(out.InCells, grid.CellName(row, col))
				}
			}
		}
	})
	return out
}
