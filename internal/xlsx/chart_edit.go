package xlsx

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"fmt"
	"html"
	"io"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Changing and deleting a chart that is there. Both work on the package's
// parts, not through excelize, which knows only the charts it writes: what a
// change does not name stays byte for byte, whoever made the chart.

// ChartEdit is what to change of a chart. References are as ChartRef gives
// them; what is empty stays.
type ChartEdit struct {
	Title string
	// First and Last give the ranges the chart draws another first or last
	// line: a row, or a column with Cols.
	First, Last int
	Cols        bool
	// Categories is the range of the categories, for every series.
	Categories string
	// Values are the series from now on, Add ones to add and Drop ones to
	// leave out, by their name or values.
	Values, Add, Drop []string

	// What only a chart in the house style has; House brings another into it.
	House          bool
	Type, Subtitle string
	Focus, Against string // by name; "none" for nothing
}

func (ed ChartEdit) ofHouse() bool {
	return ed.House || ed.Type != "" || ed.Subtitle != "" || ed.Focus != "" || ed.Against != ""
}

// ChartChange tells what became of a chart.
type ChartChange struct {
	Before, After []byte // the file
	Was, Now      grid.Chart
	Notes         []string
	Spec          *ChartSpec // of a chart in the house style, as it is now
}

var (
	chartAnchorEl = regexp.MustCompile(`(?s)<(?:\w+:)?twoCellAnchor\b.*?</(?:\w+:)?twoCellAnchor>|<(?:\w+:)?oneCellAnchor\b.*?</(?:\w+:)?oneCellAnchor>|<(?:\w+:)?absoluteAnchor\b.*?</(?:\w+:)?absoluteAnchor>`)
	fromEl        = regexp.MustCompile(`(?s)<(?:\w+:)?from>.*?<(?:\w+:)?col>\s*(\d+)\s*<.*?<(?:\w+:)?row>\s*(\d+)\s*<.*?</(?:\w+:)?from>`)
	chartID       = regexp.MustCompile(`<(?:\w+:)?chart\b[^>]*?\b\w+:id="([^"]*)"`)
	groupEl       = regexp.MustCompile(`<(?:\w+:)?grpSp>`)

	serEl      = regexp.MustCompile(`(?s)<(?:\w+:)?ser>.*?</(?:\w+:)?ser>`)
	serTx      = regexp.MustCompile(`(?s)<(?:\w+:)?tx>.*?</(?:\w+:)?tx>`)
	serCat     = regexp.MustCompile(`(?s)<(?:\w+:)?(?:cat|xVal)>.*?</(?:\w+:)?(?:cat|xVal)>`)
	serVal     = regexp.MustCompile(`(?s)<(?:\w+:)?(?:val|yVal)>.*?</(?:\w+:)?(?:val|yVal)>`)
	serNumber  = regexp.MustCompile(`(<(?:\w+:)?(?:idx|order) val=")(\d+)(")`)
	serOwn     = regexp.MustCompile(`(?s)<(?:\w+:)?dPt>.*?</(?:\w+:)?dPt>|<(?:\w+:)?trendline>.*?</(?:\w+:)?trendline>|<(?:\w+:)?errBars>.*?</(?:\w+:)?errBars>`)
	elTag      = regexp.MustCompile(`<(/?)(?:\w+:)?(\w+)\b[^>]*?(/?)>`)
	rgbColor   = regexp.MustCompile(`(<(?:\w+:)?srgbClr val=")([0-9A-Fa-f]{6})(")`)
	accent     = regexp.MustCompile(`(<(?:\w+:)?schemeClr val=")accent([1-6])(")`)
	chartRoot  = regexp.MustCompile(`<((?:\w+:)?)chartSpace\b`)
	chartInner = regexp.MustCompile(`<(?:\w+:)?chart>`)
	plotStart  = regexp.MustCompile(`<(?:\w+:)?plotArea>`)
	plotEnd    = regexp.MustCompile(`</(?:\w+:)?plotArea>`)
	titleEl    = regexp.MustCompile(`(?s)<(?:\w+:)?title>.*?</(?:\w+:)?title>`)
	noTitle    = regexp.MustCompile(`(<(?:\w+:)?autoTitleDeleted val=")(?:1|true)(")`)
	runEl      = regexp.MustCompile(`(?s)<(?:\w+:)?r>.*?</(?:\w+:)?r>`)
	runTextEl  = regexp.MustCompile(`(?s)(<(?:\w+:)?t(?:\s[^>]*)?>).*?(</(?:\w+:)?t>)`)
	legendEl   = regexp.MustCompile(`<(?:\w+:)?legend\b`)
	plotGroup  = regexp.MustCompile(`(?s)<(?:\w+:)?\w+Chart>.*?</(?:\w+:)?\w+Chart>`)
	plotAxis   = regexp.MustCompile(`(?s)<(?:\w+:)?(?:cat|val|date|ser)Ax>.*?</(?:\w+:)?(?:cat|val|date|ser)Ax>`)
	axisID     = regexp.MustCompile(`<(?:\w+:)?axId val="([^"]*)"`)
	crossID    = regexp.MustCompile(`(<(?:\w+:)?crossAx val=")([^"]*)(")`)
	pieGroup   = regexp.MustCompile(`<(?:\w+:)?(?:pie|pie3D|ofPie)Chart>`)
)

// chartAt finds a chart: the part it is in, and its drawing's part and the
// anchor there. cell is "" for the only chart of a sheet (a chart sheet has
// no cells).
func (p *pkg) chartAt(sheet, cell string) (part, drawing string, anchor []byte, err error) {
	at := ""
	for name, sp := range p.drawnSheets() {
		if strings.EqualFold(name, sheet) {
			sheet, at = name, sp
		}
	}
	if at == "" {
		return "", "", nil, fmt.Errorf("sheet %q not found", sheet)
	}
	if drawing = p.sheetParts(at).drawing; drawing == "" {
		return "", "", nil, fmt.Errorf("%s has no charts", grid.QuoteSheet(sheet))
	}
	b, err := p.raw(drawing)
	if err != nil {
		return "", "", nil, err
	}
	rels, err := p.rels(path.Join(path.Dir(drawing), "_rels", path.Base(drawing)+".rels"), path.Dir(drawing))
	if err != nil {
		return "", "", nil, err
	}
	var anchors, found []string
	for _, el := range chartAnchorEl.FindAll(b, -1) {
		ids := chartID.FindAllSubmatch(el, -1)
		if len(ids) == 0 {
			continue
		}
		where := ""
		if g := fromEl.FindSubmatch(el); g != nil {
			c, _ := strconv.Atoi(string(g[1]))
			r, _ := strconv.Atoi(string(g[2]))
			where = grid.CellName(r+1, c+1)
		}
		anchors = append(anchors, where)
		if cell != "" && !strings.EqualFold(where, cell) {
			continue
		}
		found = append(found, where)
		if len(ids) > 1 || groupEl.Match(el) {
			return "", "", nil, fmt.Errorf("the chart at %s is grouped with other drawings, which sheets does not take apart: ungroup it in Excel first", where)
		}
		for _, r := range rels {
			if r.ID == string(ids[0][1]) {
				part, anchor = r.Target, el // the last drawn is on top
			}
		}
	}
	switch {
	case len(anchors) == 0:
		return "", "", nil, fmt.Errorf("%s has no charts", grid.QuoteSheet(sheet))
	case len(found) == 0:
		return "", "", nil, fmt.Errorf("no chart anchored at %s (charts on %s are at %s)", cell, grid.QuoteSheet(sheet), strings.Join(anchors, ", "))
	case len(found) > 1 && cell == "":
		return "", "", nil, fmt.Errorf("%s has %d charts: name one by its cell (%s)", grid.QuoteSheet(sheet), len(found), strings.Join(anchors, ", "))
	case part == "":
		return "", "", nil, fmt.Errorf("the chart at %s has no part in the file", cell)
	}
	return part, drawing, anchor, nil
}

// drawnSheets are the parts of the sheets, chart sheets too, by name.
func (p *pkg) drawnSheets() map[string]string {
	out := map[string]string{}
	wbPath, relsPath, sheets, err := p.workbookParts()
	if err != nil {
		return out
	}
	for name, part := range sheets {
		out[name] = part
	}
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil {
		return out
	}
	list, err := p.sheetList(wbPath)
	if err != nil {
		return out
	}
	for _, s := range list {
		for _, r := range rels {
			if r.ID == s.relID() && strings.HasSuffix(r.Type, "/chartsheet") {
				out[s.Name] = r.Target
			}
		}
	}
	return out
}

// repack is the package with parts written anew, or left out (nil).
func (p *pkg) repack(data []byte, parts map[string][]byte) ([]byte, error) {
	return repackParts(data, parts, false)
}

func repackParts(data []byte, parts map[string][]byte, stream bool) ([]byte, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	if stream {
		// A quick edit can write one or many steps. Pack a renewed
		// stamp exactly as the streaming editor packs the final step.
		zw.RegisterCompressor(zip.Deflate, func(w io.Writer) (io.WriteCloser, error) { return flate.NewWriter(w, levelStream) })
	}
	for _, zf := range zr.File {
		b, changed := parts[strings.ToLower(zf.Name)]
		switch {
		case !changed:
			err = copyRaw(zw, zf)
		case b != nil:
			h := &zip.FileHeader{Name: zf.Name, Method: zip.Deflate}
			if !stream {
				h.Modified = zf.Modified
			}
			w, e := zw.CreateHeader(h)
			if err = e; err == nil {
				_, err = w.Write(b)
			}
		}
		if err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// saveParts writes a file with parts changed, or in a dry run asks whether it
// could be.
func (p *pkg) saveParts(path string, data []byte, parts map[string][]byte, dryRun bool) ([]byte, error) {
	out, err := p.repack(data, parts)
	if err != nil {
		return nil, err
	}
	return out, saveWhole(path, out, dryRun)
}

// readForParts is for edits of package parts that go through neither
// editor. They must not repack a workbook the editors would refuse.
func readForParts(path string) ([]byte, *grid.Workbook, error) {
	data, err := readFile(path)
	if err != nil {
		return nil, nil, err
	}
	wb, err := readForEdit(data)
	if err != nil {
		return nil, nil, fmt.Errorf("%s: %w", path, err)
	}
	return data, wb, nil
}

// DeleteChart takes the chart anchored at a cell off its sheet, and the parts
// that were there for it alone out of the file.
func DeleteChart(path, sheet, cell string, dryRun bool) (*ChartChange, error) {
	data, _, err := readForParts(path)
	if err != nil {
		return nil, err
	}
	p, _, err := openPkg(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	part, drawing, anchor, err := p.chartAt(sheet, cell)
	if err != nil {
		return nil, err
	}
	res := &ChartChange{Before: data, Was: p.chart(part)}
	b, err := p.raw(drawing)
	if err != nil {
		return nil, err
	}
	at := bytes.LastIndex(b, anchor)
	b = append(append([]byte{}, b[:at]...), b[at+len(anchor):]...)
	parts := map[string][]byte{strings.ToLower(drawing): b}
	if err := p.dropRels(drawing, b, parts); err != nil {
		return nil, err
	}
	if res.After, err = p.repack(data, parts); err != nil {
		return nil, err
	}
	if res.After, err = nameCharts(res.After, nil); err != nil {
		return nil, err
	}
	return res, saveWhole(path, res.After, dryRun)
}

func saveWhole(path string, out []byte, dryRun bool) error {
	if dryRun {
		return wouldSave(path, out, nil)
	}
	return writeAtomic(path, out)
}

// dropRels takes the relationships of a part to charts it no longer names out
// of the package, with the parts nothing else uses. parts gets what changes.
func (p *pkg) dropRels(part string, now []byte, parts map[string][]byte) error {
	relsOf := func(part string) string { return path.Join(path.Dir(part), "_rels", path.Base(part)+".rels") }
	relsPart := relsOf(part)
	rels, err := p.rels(relsPart, path.Dir(part))
	if err != nil {
		return err
	}
	var gone []string
	drop := map[string]bool{}
	for _, r := range rels {
		if (strings.HasSuffix(r.Type, "/chart") || strings.HasSuffix(r.Type, "/chartEx")) && !bytes.Contains(now, []byte(`"`+r.ID+`"`)) {
			drop[r.ID] = true
			gone = append(gone, r.Target)
		}
	}
	b, err := p.raw(relsPart)
	if err != nil {
		return err
	}
	parts[strings.ToLower(relsPart)] = relEl.ReplaceAllFunc(b, func(m []byte) []byte {
		if drop[tagText(m, " Id")] {
			return nil
		}
		return m
	})
	// What the parts that stay still use.
	for len(gone) > 0 {
		t := gone[0]
		gone = gone[1:]
		low := strings.ToLower(strings.TrimPrefix(t, "/"))
		if b, done := parts[low]; done && b == nil || p.files[low] == nil || p.usedPart(low, parts) {
			continue
		}
		parts[low] = nil
		own := relsOf(low)
		if p.files[own] == nil {
			continue
		}
		if rs, err := p.rels(own, path.Dir(low)); err == nil {
			for _, r := range rs {
				if r.TargetMode != "External" {
					gone = append(gone, r.Target)
				}
			}
		}
		parts[own] = nil
	}
	const types = "[content_types].xml"
	if b, err = p.raw(types); err != nil {
		return err
	}
	parts[types] = ctOverride.ReplaceAllFunc(b, func(m []byte) []byte {
		if b, ok := parts[strings.ToLower(strings.TrimPrefix(tagText(m, " PartName"), "/"))]; ok && b == nil {
			return nil
		}
		return m
	})
	return nil
}

// usedPart tells whether a relationship of a part that stays names a part.
func (p *pkg) usedPart(low string, parts map[string][]byte) bool {
	for name := range p.files {
		if !strings.HasSuffix(name, ".rels") {
			continue
		}
		dir := path.Dir(path.Dir(name))
		if b, changed := parts[name]; changed {
			if b == nil {
				continue
			}
			for _, el := range relEl.FindAll(b, -1) {
				t := html.UnescapeString(tagText(el, " Target"))
				if !strings.HasPrefix(t, "/") {
					t = path.Join(dir, t)
				}
				if strings.EqualFold(strings.TrimPrefix(t, "/"), low) {
					return true
				}
			}
			continue
		}
		rels, err := p.rels(name, dir)
		if err != nil {
			return true // not known: it stays
		}
		for _, r := range rels {
			if strings.EqualFold(strings.TrimPrefix(r.Target, "/"), low) {
				return true
			}
		}
	}
	return false
}

// SetChart gives a chart that is there other data, series or a title.
func SetChart(path, sheet, cell string, ed ChartEdit, dryRun bool) (*ChartChange, error) {
	data, wb, err := readForParts(path)
	if err != nil {
		return nil, err
	}
	p, _, err := openPkg(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	part, drawing, anchor, err := p.chartAt(sheet, cell)
	if err != nil {
		return nil, err
	}
	b, err := p.raw(part)
	if err != nil {
		return nil, err
	}
	if done, res, err := p.setHouse(path, data, wb, houseChart{sheet: sheet, cell: cell, part: part, drawing: drawing, anchor: anchor}, ed, dryRun); done || err != nil {
		return res, err
	}
	if !chartRoot.Match(b) || bytes.Contains(b, []byte("drawing/2014/chartex")) {
		return nil, fmt.Errorf("the chart is of a kind newer than Excel 2016's others (waterfall, treemap, funnel, …), which sheets does not change")
	}
	res := &ChartChange{Before: data, Was: p.chart(part)}
	// A series' name is what its cell holds; its copy in the chart may be
	// missing, or of another time.
	name := func(string) string { return "" }
	if len(ed.Drop) > 0 {
		l, err := readLines(data)
		if err != nil {
			return nil, err
		}
		defer l.close()
		name = l.textAt
	}
	if b, err = editChart(b, ed, res, name); err != nil {
		return nil, err
	}
	if res.After, err = p.saveParts(path, data, map[string][]byte{strings.ToLower(part): b}, dryRun); err != nil {
		return nil, err
	}
	q, _, err := openPkg(res.After)
	if err != nil {
		return nil, err
	}
	res.Now = q.chart(part)
	return res, nil
}

func editChart(b []byte, ed ChartEdit, res *ChartChange, name func(ref string) string) ([]byte, error) {
	var err error
	if ed.First > 0 || ed.Last > 0 {
		if b, err = stretchChart(b, ed, res); err != nil {
			return nil, err
		}
	}
	if len(ed.Values)+len(ed.Add)+len(ed.Drop) > 0 {
		if b, err = chartSeries(b, ed, res, name); err != nil {
			return nil, err
		}
	}
	if ed.Categories != "" {
		b = serEl.ReplaceAllFunc(b, func(ser []byte) []byte {
			if !serCat.Match(ser) {
				at := serVal.FindIndex(ser)
				if at == nil {
					return ser
				}
				c := prefixOf(ser)
				cat := `<` + c + `cat><` + c + `strRef><` + c + `f>` + string(xmlEscape(ed.Categories)) + `</` + c + `f></` + c + `strRef></` + c + `cat>`
				return slices.Concat(ser[:at[0]], []byte(cat), ser[at[0]:])
			}
			return serCat.ReplaceAllFunc(ser, func(m []byte) []byte { return pointAt(m, ed.Categories) })
		})
	}
	if ed.Title != "" {
		b = titleChart(b, ed.Title, res)
	}
	return b, nil
}

func prefixOf(el []byte) string {
	i, j := 1, bytes.IndexAny(el, " />")
	if k := bytes.IndexByte(el, ':'); k > 0 && k < bytes.IndexByte(el, '>') && (j < i || k < j || j < 0) {
		return string(el[i : k+1])
	}
	return ""
}

// pointAt gives the reference in a series' element another range. Its copy of
// the data goes: Excel reads the cells when it opens the file.
func pointAt(el []byte, ref string) []byte {
	was := el
	el = chartRef.ReplaceAllFunc(el, func(m []byte) []byte {
		m = chartCache.ReplaceAll(m, nil)
		return chartF.ReplaceAllFunc(m, func(f []byte) []byte {
			g := chartF.FindSubmatch(f)
			return slices.Concat(g[1], []byte(xmlEscape(ref)), g[3])
		})
	})
	if chartRef.Match(was) {
		return el
	}
	// Written out in the chart, not read from cells.
	kind := "numRef"
	if bytes.Contains(was, []byte("strLit")) {
		kind = "strRef"
	}
	open := bytes.IndexByte(was, '>') + 1
	end := bytes.LastIndex(was, []byte("</"))
	c := prefixOf(was)
	return slices.Concat(was[:open], []byte(`<`+c+kind+`><`+c+`f>`+string(xmlEscape(ref))+`</`+c+`f></`+c+kind+`>`), was[end:])
}

// chartArea reads a chart's reference: one area on a sheet.
func chartArea(ref string) (sheet string, r grid.Range, ok bool) {
	at, err := grid.ParseRef(ref, nil) // a $ in the sheet's name is of it
	if err != nil || at.Range == nil || at.Sheet == "" || at.Range.OpenDown() || at.Range.OpenRight() {
		return "", grid.Range{}, false
	}
	return at.Sheet, *at.Range, true
}

// child finds an element right inside another, not one deeper: a series' name
// is not the text of a label of one of its points. Nil when there is none.
func child(el []byte, name string) []int {
	depth, from := 0, 0
	for _, m := range elTag.FindAllSubmatchIndex(el, -1) {
		ends, alone := m[2] < m[3], m[6] < m[7]
		if depth == 1 && !ends && string(el[m[4]:m[5]]) == name {
			if alone {
				return m[:2]
			}
			from = m[0]
		}
		switch {
		case ends:
			if depth--; depth == 1 && from > 0 {
				return []int{from, m[1]}
			}
		case !alone:
			depth++
		}
	}
	return nil
}

// serName is a series' own name element.
func serName(ser []byte) []byte {
	if at := child(ser, "tx"); at != nil {
		return ser[at[0]:at[1]]
	}
	return nil
}

// inChild rewrites an element right inside another.
func inChild(el []byte, name string, to func([]byte) []byte) []byte {
	at := child(el, name)
	if at == nil {
		return el
	}
	return slices.Concat(el[:at[0]], to(bytes.Clone(el[at[0]:at[1]])), el[at[1]:])
}

// nameAtCell has a series' name read from a cell.
func nameAtCell(ser []byte, ref string) []byte {
	return inChild(ser, "tx", func(tx []byte) []byte {
		if chartRef.Match(tx) {
			return pointAt(tx, ref)
		}
		c := prefixOf(tx)
		return []byte(`<` + c + `tx><` + c + `strRef><` + c + `f>` + string(xmlEscape(ref)) + `</` + c + `f></` + c + `strRef></` + c + `tx>`)
	})
}

// likeIt is a series to make another from: without what is said of its own
// points (their colours, labels, a trend, a range of labels).
func likeIt(ser []byte, number int) []byte {
	drop := func([]byte) []byte { return nil }
	ser = inChild(serOwn.ReplaceAll(ser, nil), "extLst", drop)
	ser = inChild(ser, "dLbls", func(el []byte) []byte {
		for child(el, "dLbl") != nil {
			el = inChild(el, "dLbl", drop)
		}
		if ext := child(el, "extLst"); ext != nil && bytes.Contains(el[ext[0]:ext[1]], []byte("DataLabelsRange")) {
			el = inChild(el, "extLst", drop)
		}
		return el
	})
	for _, k := range []string{"idx", "order"} {
		ser = inChild(ser, k, func(el []byte) []byte {
			return serNumber.ReplaceAll(el, []byte("${1}"+strconv.Itoa(number)+"${3}"))
		})
	}
	return ser
}

func refIn(el []byte) string {
	if g := chartF.FindSubmatch(el); g != nil {
		return html.UnescapeString(string(g[2]))
	}
	return ""
}

// stretchChart gives the ranges a chart draws another first or last line:
// those that begin, or end, where most of its series do.
func stretchChart(b []byte, ed ChartEdit, res *ChartChange) ([]byte, error) {
	line := func(r *grid.Range) (first, last *int, along bool) {
		if ed.Cols {
			return &r.C1, &r.C2, r.R1 == r.R2 || r.C2 > r.C1
		}
		return &r.R1, &r.R2, r.C1 == r.C2 || r.R2 > r.R1
	}
	firsts, lasts := map[int]int{}, map[int]int{}
	var unread []string
	for _, ser := range serEl.FindAll(b, -1) {
		ref := refIn(serVal.Find(ser))
		_, r, ok := chartArea(ref)
		if !ok {
			if ref != "" {
				unread = append(unread, ref)
			}
			continue
		}
		if first, last, along := line(&r); along {
			firsts[*first]++
			lasts[*last]++
		}
	}
	most := func(m map[int]int) int {
		at, n := 0, 0
		for k, v := range m {
			if v > n || v == n && k > at {
				at, n = k, v
			}
		}
		return at
	}
	first, last := most(firsts), most(lasts)
	if last == 0 {
		if len(unread) > 0 {
			return nil, fmt.Errorf("the chart reads %s, not a plain range: give its data with --x and --y, or, where that is a name, give the name other cells (sheets name)", strings.Join(unread, ", "))
		}
		return nil, fmt.Errorf("the chart's ranges do not lie along %s", map[bool]string{true: "columns", false: "rows"}[ed.Cols])
	}
	if ed.First > max(last, ed.Last) || ed.Last > 0 && ed.Last < max(1, ed.First) || ed.Last > 0 && ed.First == 0 && ed.Last < first {
		return nil, fmt.Errorf("the chart's data runs from %d to %d: it cannot end before it begins", first, last)
	}
	other := 0
	b = serEl.ReplaceAllFunc(b, func(ser []byte) []byte {
		name := serName(ser)
		return chartRef.ReplaceAllFunc(ser, func(m []byte) []byte {
			if name != nil && bytes.Contains(name, m) {
				return m
			}
			changed := false
			m = chartF.ReplaceAllFunc(m, func(f []byte) []byte {
				g := chartF.FindSubmatch(f)
				sheet, r, ok := chartArea(html.UnescapeString(string(g[2])))
				if !ok {
					other++
					return f
				}
				from, to, along := line(&r)
				if !along {
					return f
				}
				was := r
				if ed.First > 0 && *from == first {
					*from = ed.First
				}
				if ed.Last > 0 && *to == last {
					*to = ed.Last
				}
				if r == was {
					return f
				}
				changed = true
				return slices.Concat(g[1], []byte(xmlEscape(ChartRef(sheet, r))), g[3])
			})
			if changed {
				m = chartCache.ReplaceAll(m, nil)
			}
			return m
		})
	})
	if other > 0 {
		res.Notes = append(res.Notes, fmt.Sprintf("%d of the chart's references are not plain ranges and stay as they were", other))
	}
	return b, nil
}

// chartSeries sets which series a chart has. One that stays, or takes the
// place of another, keeps how it looks; one more looks like the last, in a
// colour of its own.
func chartSeries(b []byte, ed ChartEdit, res *ChartChange, nameAt func(ref string) string) ([]byte, error) {
	spans := serEl.FindAllIndex(b, -1)
	if len(spans) == 0 {
		return nil, fmt.Errorf("the chart has no series to change")
	}
	type series struct {
		el          []byte
		name, value string
		gone        bool
	}
	shown := func(s series) string {
		if n := nameAt(s.name); n != "" {
			return n
		}
		return cachedText(serName(s.el))
	}
	var have []series
	for _, s := range spans {
		el := b[s[0]:s[1]]
		have = append(have, series{el: el, name: refIn(serName(el)), value: refIn(serVal.Find(el))})
	}
	same := func(a, b string) bool { // the same line of cells, however long
		sa, ra, ok1 := chartArea(a)
		sb, rb, ok2 := chartArea(b)
		return ok1 && ok2 && strings.EqualFold(sa, sb) && (ra.C1 == ra.C2 && rb.C1 == rb.C2 && ra.C1 == rb.C1 && ra.R1 <= rb.R2 && rb.R1 <= ra.R2 || ra.R1 == ra.R2 && rb.R1 == rb.R2 && ra.R1 == rb.R1 && ra.C1 <= rb.C2 && rb.C1 <= ra.C2)
	}
	// repoint gives series i other values; its name goes along.
	repoint := func(i int, ref string) {
		s := &have[i]
		// A name typed in the chart is the series', as long as it stays on its
		// line of cells.
		typed := s.name == "" && same(s.value, ref)
		if name := movedName(s.name, s.value, ref); name != "" && !typed {
			s.el = nameAtCell(s.el, name)
			s.name = name
		}
		s.el = alongside(s.el, s.value, ref)
		s.el = serVal.ReplaceAllFunc(s.el, func(m []byte) []byte { return pointAt(m, ref) })
		s.value = ref
	}
	for _, d := range ed.Drop {
		found := false
		for i := range have {
			if n := shown(have[i]); strings.EqualFold(n, d) && n != "" || sameRef(have[i].value, d) || sameRef(have[i].name, d) || same(have[i].value, d) {
				have[i].gone, found = true, true
			}
		}
		if !found {
			var names []string
			for _, s := range have {
				n := shown(s)
				if n == "" {
					n = s.value
				}
				names = append(names, n)
			}
			return nil, fmt.Errorf("the chart has no series %s (series: %s)", d, strings.Join(names, ", "))
		}
	}
	add := slices.Clone(ed.Add)
	if len(ed.Values) > 0 {
		used := map[int]bool{}
		var fresh []string
		for _, v := range ed.Values {
			i := slices.IndexFunc(have, func(s series) bool { return !s.gone && same(s.value, v) })
			if i < 0 || used[i] {
				fresh = append(fresh, v)
				continue
			}
			used[i] = true
			repoint(i, v)
		}
		for i := range have {
			if used[i] || have[i].gone {
				continue
			}
			if len(fresh) > 0 {
				repoint(i, fresh[0])
				fresh = fresh[1:]
			} else {
				have[i].gone = true
			}
		}
		add = append(fresh, add...)
	}
	model := -1
	for i, s := range have {
		if !s.gone {
			model = i
		}
	}
	if model < 0 && len(add) == 0 {
		return nil, fmt.Errorf("a chart needs at least one series: sheets chart delete takes the chart away")
	}
	if model < 0 { // every one replaced: the first shows how they look
		model = 0
		have[0].gone = false
		repoint(0, add[0])
		add = add[1:]
	}
	if len(add) > 0 && pieGroup.Match(b) {
		return nil, fmt.Errorf("a pie shows one series")
	}
	left := 0
	for _, s := range have {
		if !s.gone {
			left++
		}
	}
	if len(add) > 0 && left+len(add) > MaxSeries {
		return nil, fmt.Errorf("%d series is too many to tell apart (at most %d)", left+len(add), MaxSeries)
	}
	number := 0
	for _, g := range serNumber.FindAllSubmatch(b, -1) {
		n, _ := strconv.Atoi(string(g[2]))
		number = max(number, n+1)
	}
	all := bytes.Join(serEl.FindAll(b, -1), nil)
	var more []byte
	for _, v := range add {
		m := have[model]
		el := likeIt(m.el, number)
		number++
		el = freshColor(el, all)
		all = append(all, el...)
		if name := movedName(m.name, m.value, v); name != "" {
			el = nameAtCell(el, name)
		} else if serName(el) != nil {
			el = inChild(el, "tx", func([]byte) []byte { return nil })
			res.Notes = append(res.Notes, "the series over "+v+" has no name: no cell is known to hold it")
		}
		el = alongside(el, m.value, v)
		el = serVal.ReplaceAllFunc(el, func(t []byte) []byte { return pointAt(t, v) })
		more = append(more, el...)
	}
	var out []byte
	at := 0
	for i, s := range spans {
		out = append(out, b[at:s[0]]...)
		at = s[1]
		if !have[i].gone {
			out = append(out, have[i].el...)
		}
		if i == model {
			out = append(out, more...)
		}
	}
	out = dropEmptyGroups(append(out, b[at:]...))
	if left+len(add) > 1 && len(spans) == 1 && !legendEl.Match(out) {
		if end := plotEnd.FindIndex(out); end != nil {
			c := prefixOf(out[plotStart.FindIndex(out)[0]:])
			out = slices.Concat(out[:end[1]], []byte(`<`+c+`legend><`+c+`legendPos val="t"/><`+c+`overlay val="0"/></`+c+`legend>`), out[end[1]:])
			res.Notes = append(res.Notes, "it has a legend now, to tell its series apart")
		}
	}
	return out, nil
}

// alongside gives a series' categories the lines its values are to have,
// where they had the lines of the old ones.
func alongside(el []byte, was, ref string) []byte {
	_, w, ok1 := chartArea(was)
	_, r, ok2 := chartArea(ref)
	return serCat.ReplaceAllFunc(el, func(m []byte) []byte {
		sheet, c, ok := chartArea(refIn(m))
		switch {
		case !ok || !ok1 || !ok2:
			return m
		case w.C1 == w.C2 && r.C1 == r.C2 && c.R1 == w.R1 && c.R2 == w.R2 && (r.R1 != w.R1 || r.R2 != w.R2):
			c.R1, c.R2 = r.R1, r.R2
		case w.R1 == w.R2 && r.R1 == r.R2 && c.C1 == w.C1 && c.C2 == w.C2 && (r.C1 != w.C1 || r.C2 != w.C2):
			c.C1, c.C2 = r.C1, r.C2
		default:
			return m
		}
		return pointAt(m, ChartRef(sheet, c))
	})
}

// dropEmptyGroups takes out the kinds of a chart (its line, of columns and a
// line) left without a series, and the axes only they had.
func dropEmptyGroups(b []byte) []byte {
	gone, ids := false, map[string]bool{}
	var pairs [][]string // the axes of each kind left
	b = plotGroup.ReplaceAllFunc(b, func(g []byte) []byte {
		if !serEl.Match(g) {
			gone = true
			return nil
		}
		var p []string
		for _, m := range axisID.FindAllSubmatch(g, -1) {
			p = append(p, string(m[1]))
			ids[string(m[1])] = true
		}
		pairs = append(pairs, p)
		return g
	})
	if !gone {
		return b
	}
	return plotAxis.ReplaceAllFunc(b, func(ax []byte) []byte {
		id := ""
		if m := axisID.FindSubmatch(ax); m != nil {
			id = string(m[1])
		}
		if !ids[id] {
			return nil
		}
		return crossID.ReplaceAllFunc(ax, func(m []byte) []byte {
			g := crossID.FindSubmatch(m)
			if ids[string(g[2])] {
				return m
			}
			for _, p := range pairs {
				for _, other := range p {
					if other != id && slices.Contains(p, id) {
						return slices.Concat(g[1], []byte(other), g[3])
					}
				}
			}
			return m
		})
	})
}

func sameRef(a, b string) bool {
	sa, ra, ok1 := chartArea(a)
	sb, rb, ok2 := chartArea(b)
	return ok1 && ok2 && strings.EqualFold(sa, sb) && ra == rb
}

// movedName is the name's cell of a series whose values are now ref: as far
// from them as it was from the old ones; else the cell before them. "" when it is not
// known.
func movedName(name, was, ref string) string {
	rs, r, ok := chartArea(ref)
	if !ok {
		return ""
	}
	down, across := r.C1 == r.C2, r.R1 == r.R2
	if name != "" {
		ns, n, ok1 := chartArea(name)
		ws, w, ok2 := chartArea(was)
		if !ok1 || !ok2 || !strings.EqualFold(ns, ws) {
			return "" // it is somewhere else, or a text: nothing says where the new one's is
		}
		switch {
		case down && w.C1 == w.C2 && n.C1 == w.C1 && n.R2 < w.R1 && n.R2 < r.R1:
			return ChartRef(rs, grid.Range{R1: n.R1, C1: r.C1, R2: n.R2, C2: r.C1})
		case across && w.R1 == w.R2 && n.R1 == w.R1 && n.C2 < w.C1 && n.C2 < r.C1:
			return ChartRef(rs, grid.Range{R1: r.R1, C1: n.C1, R2: r.R1, C2: n.C2})
		}
	}
	switch {
	case down && r.R1 > 1:
		return ChartRef(rs, grid.Range{R1: r.R1 - 1, C1: r.C1, R2: r.R1 - 1, C2: r.C1})
	case across && r.C1 > 1:
		return ChartRef(rs, grid.Range{R1: r.R1, C1: r.C1 - 1, R2: r.R1, C2: r.C1 - 1})
	}
	return ""
}

var cacheText = regexp.MustCompile(`(?s)<(?:\w+:)?v>(.*?)</(?:\w+:)?v>`)

// cachedText is the text a series' name showed when the chart was saved.
func cachedText(tx []byte) string {
	if g := cacheText.FindSubmatch(tx); g != nil {
		return html.UnescapeString(string(g[1]))
	}
	return ""
}

// freshColor gives a series that is another's copy a colour no other has:
// the next of the theme's or, where they are written out, of the palette.
func freshColor(el, all []byte) []byte {
	if g := accent.FindSubmatch(el); g != nil {
		for _, n := range []string{"1", "2", "3", "4", "5", "6"} {
			if !bytes.Contains(all, []byte(`"accent`+n+`"`)) {
				return bytes.ReplaceAll(el, []byte(`"accent`+string(g[2])+`"`), []byte(`"accent`+n+`"`))
			}
		}
		return el
	}
	own := ""
	for _, g := range rgbColor.FindAllSubmatch(el, -1) {
		if v := strings.ToUpper(string(g[2])); v != "FFFFFF" {
			own = string(g[2])
			break
		}
	}
	if own == "" {
		return el
	}
	upper := bytes.ToUpper(all)
	for _, p := range Palette {
		if !bytes.Contains(upper, []byte(`"`+p+`"`)) {
			return bytes.ReplaceAll(el, []byte(`"`+own+`"`), []byte(`"`+p+`"`))
		}
	}
	return el
}

// titleChart gives the chart a title in the look the old one had.
func titleChart(b []byte, text string, res *ChartChange) []byte {
	t := []byte(xmlEscape(text))
	b = noTitle.ReplaceAll(b, []byte("${1}0${2}"))
	plot := plotStart.FindIndex(b)
	if plot == nil {
		return b
	}
	if at := titleEl.FindIndex(b[:plot[0]]); at != nil {
		el := b[at[0]:at[1]]
		if runs := runEl.FindAllIndex(el[:lineUnder(el)], -1); len(runs) > 0 {
			// One paragraph with one run, the first's look on all of it.
			first := runTextEl.ReplaceAllFunc(el[runs[0][0]:runs[0][1]], func(m []byte) []byte {
				g := runTextEl.FindSubmatch(m)
				return slices.Concat(g[1], t, g[2])
			})
			tail := el[runs[len(runs)-1][1]:]
			return slices.Concat(b[:at[0]], el[:runs[0][0]], first, tail, b[at[1]:])
		}
		if tx := serTx.FindIndex(el); tx != nil {
			if ref := refIn(el[tx[0]:tx[1]]); ref != "" {
				res.Notes = append(res.Notes, "the title was read from "+ref+"; it is text of its own now")
			}
			return slices.Concat(b[:at[0]], el[:tx[0]], titleText(prefixOf(el), t), el[tx[1]:], b[at[1]:])
		}
		open := bytes.IndexByte(el, '>') + 1
		return slices.Concat(b[:at[0]], el[:open], titleText(prefixOf(el), t), el[open:], b[at[1]:])
	}
	in := chartInner.FindIndex(b)
	if in == nil {
		return b
	}
	c := prefixOf(b[in[0]:])
	return slices.Concat(b[:in[1]], []byte(`<`+c+`title>`), titleText(c, t), []byte(`<`+c+`overlay val="0"/></`+c+`title>`), b[in[1]:])
}

var (
	titlePara = regexp.MustCompile(`(?s)<(?:\w+:)?p>.*?</(?:\w+:)?p>`)
	runSize   = regexp.MustCompile(`<(?:\w+:)?(?:rPr|defRPr)\b[^>]*\bsz="(\d+)"`)
	boldRun   = regexp.MustCompile(`<(?:\w+:)?rPr\b[^>]*\bb="(?:1|true)"`)
)

// lineUnder is where a title's words end: at the line under it, where the title
// is bold and what follows is neither that nor as large (titleOf), else at the end. That line has the unit, and
// stays.
func lineUnder(el []byte) int {
	size := func(p []byte) int {
		if r := runEl.Find(p); r != nil && runSize.Match(r) {
			p = r
		}
		if g := runSize.FindSubmatch(p); g != nil {
			n, _ := strconv.Atoi(string(g[1]))
			return n
		}
		return 0
	}
	first := 0
	for i, p := range titlePara.FindAllIndex(el, -1) {
		bold, own := boldRun.Match(el[p[0]:p[1]]), size(el[p[0]:p[1]])
		if i == 0 {
			first = own
		}
		if i == 0 && !bold {
			break
		}
		if !bold && own > 0 && own < first && runEl.Match(el[p[0]:p[1]]) {
			return p[0]
		}
	}
	return len(el)
}

func titleText(c string, t []byte) []byte {
	const a = "http://schemas.openxmlformats.org/drawingml/2006/main"
	return []byte(`<` + c + `tx><` + c + `rich><a:bodyPr xmlns:a="` + a + `"/><a:p xmlns:a="` + a + `"><a:r><a:t>` + string(t) + `</a:t></a:r></a:p></` + c + `rich></` + c + `tx>`)
}
