package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"path"
	"reflect"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What names a cell outside the cells follows it: sparklines, page breaks,
// protected ranges, linked shapes and controls, pivot tables and the rest of
// places.go. Both editors note each edit that moves cells (or renames or
// deletes a sheet) as a followStep, and bring the parts up to date with them
// when saving, from what the file as opened says. Where each goes is what
// desktop Excel did (testdata/follow).

// followStep is one edit, as references written with their sheet see it.
type followStep struct {
	// refs rewrites what reads cells: a range over a table's rows takes in
	// rows the table gets.
	refs func(string) string
	// cells rewrites to where the cells themselves went; nothing grows.
	cells func(string) string
	// lines: whole rows or columns came or went, or a sheet was renamed;
	// not cells within a sheet, which leave drawings and page breaks alone.
	lines bool
	// moved: cells were cut and pasted; renamed: a sheet was renamed.
	moved, renamed bool
	// objects is local to one sheet. It moves anchors, not references
	// to the cells under them (a cut has a separate reference step).
	objects *objectEdit
}

// follower brings what a sheet's parts say up to the edits made.
type follower struct {
	home    string // the sheet's name as opened ("" for the workbook's own parts)
	steps   []followStep
	copied  bool // it is a copy, made since
	columns int  // first column whose movement can invalidate a row span
}

func (w *follower) add(s followStep) { w.steps = append(w.steps, s) }

const refError = "#REF!"

// formula brings a formula up to date. A reference without a sheet is on the
// follower's own, and stays without one.
func (w *follower) formula(f string) string {
	if w == nil || len(w.steps) == 0 || strings.TrimSpace(f) == "" {
		return f
	}
	lead := ""
	if strings.HasPrefix(f, "=") {
		lead, f = "=", f[1:]
	}
	home, had := w.home, f
	if home != "" {
		f = formula.OnSheet(f, home)
	}
	bare := f != had
	for _, s := range w.steps {
		f = s.refs(f)
		home = s.sheet(home)
	}
	if bare {
		f = formula.OffSheet(f, home)
		if f == grid.QuoteSheet(home)+"!"+refError {
			f = refError
		}
	}
	return lead + f
}

// sheetOf is the sheet a qualified reference names, or was when it names none.
func sheetOf(ref, was string) string {
	if sheet, _, ok := splitRef(ref); ok {
		return sheet
	}
	return was
}

func splitRef(ref string) (sheet, cells string, ok bool) {
	i := strings.LastIndex(ref, "!")
	if i < 0 || strings.Contains(ref, refError) {
		return "", "", false
	}
	sheet = ref[:i]
	if len(sheet) >= 2 && sheet[0] == '\'' && sheet[len(sheet)-1] == '\'' {
		sheet = strings.ReplaceAll(sheet[1:len(sheet)-1], "''", "'")
	}
	return sheet, ref[i+1:], true
}

// now is the sheet's name after the edits.
func (w *follower) now() string {
	home := w.home
	for _, s := range w.steps {
		home = s.sheet(home)
	}
	return home
}

// sheet is a sheet's name after the step.
func (s followStep) sheet(name string) string {
	if !s.renamed {
		return name
	}
	return sheetOf(s.cells(grid.QuoteSheet(name)+"!$A$1"), name)
}

// place is where a range of the sheet's cells went; false when they are gone.
// Cells cut and pasted to another sheet leave what was on them behind, and
// ones pasted over keep it.
func (w *follower) place(r grid.Range) (grid.Range, bool) { return w.placed(r, false) }

// placed is place; with content, for what a cell holds, false also when
// other cells were pasted over it.
func (w *follower) placed(r grid.Range, content bool) (grid.Range, bool) {
	text := grid.QuoteSheet(w.home) + "!" + r.String()
	for _, s := range w.steps {
		was, _, _ := splitRef(text)
		now := s.cells(text)
		if strings.Contains(now, refError) {
			if s.moved && !content {
				continue
			}
			return grid.Range{}, false
		}
		if to, _, ok := splitRef(now); s.moved && (!ok || !strings.EqualFold(to, was)) {
			continue // to another sheet
		}
		text = now
	}
	_, cells, ok := splitRef(text)
	if !ok {
		return grid.Range{}, false
	}
	out, err := grid.ParseRange(strings.ReplaceAll(cells, "$", ""))
	return out, err == nil
}

// line is where a whole row or column went (1-based); one deleted gives the
// one that came to its place, and false.
func (w *follower) line(n int, cols bool) (int, bool) {
	name := func(n int) string {
		if cols {
			return grid.ColName(n)
		}
		return strconv.Itoa(n)
	}
	limit := grid.MaxRows
	if cols {
		limit = grid.MaxCols
	}
	home, stays := w.home, true
	for _, s := range w.steps {
		if !s.lines {
			continue
		}
		at := func(to int) (int, bool) {
			text := s.cells(grid.QuoteSheet(home) + "!" + name(n) + ":" + name(to))
			sheet, cells, ok := splitRef(text)
			if !ok {
				return 0, false
			}
			home = sheet
			first, _, _ := strings.Cut(strings.ReplaceAll(cells, "$", ""), ":")
			if cols {
				return grid.ColIndex(first)
			}
			v, err := strconv.Atoi(first)
			return v, err == nil
		}
		if v, ok := at(n); ok {
			n = v
			continue
		}
		stays = false
		if v, ok := at(limit); ok {
			n = v
		}
	}
	return n, stays
}

// attrOf gives an attribute of a tag, and setAttrOf sets one it has.
func attrOf(tag []byte, name string) (string, bool) {
	m := regexp.MustCompile(`\s` + regexp.QuoteMeta(name) + `="([^"]*)"`).FindSubmatch(tag)
	if m == nil {
		return "", false
	}
	return html.UnescapeString(string(m[1])), true
}

func setAttrOf(tag []byte, name, value string) []byte {
	return regexp.MustCompile(`(\s`+regexp.QuoteMeta(name)+`=")[^"]*(")`).ReplaceAll(tag, []byte("${1}"+strings.ReplaceAll(attrEscape(value), "$", "$$")+"${2}"))
}

// ranges moves a list of ranges (an sqref); false when none is left.
func (w *follower) ranges(sq string) (string, bool) { return w.rangesOf(sq, false) }

func (w *follower) rangesOf(sq string, content bool) (string, bool) {
	var out []string
	for _, part := range strings.Fields(sq) {
		r, err := grid.ParseRange(strings.ReplaceAll(part, "$", ""))
		if err != nil {
			out = append(out, part)
			continue
		}
		if m, ok := w.placed(r, content); ok {
			out = append(out, m.String())
		}
	}
	return strings.Join(out, " "), len(out) > 0
}

// element is a regular expression for whole elements of a name, whatever
// prefix they have, closed on themselves or not.
func element(name string) *regexp.Regexp {
	return regexp.MustCompile(`(?s)<((?:\w+:)?)` + name + `(?:\s[^>]*)?/>|<(?:\w+:)?` + name + `(?:\s[^>]*[^/>])?>.*?</(?:\w+:)?` + name + `>`)
}

var (
	openTag      = regexp.MustCompile(`^<[^>]*>`)
	sparkGroup   = element("sparklineGroup")
	sparkOne     = element("sparkline")
	xmFEl        = regexp.MustCompile(`(<xm:f>)([^<]*)(</xm:f>)`)
	xmFWhole     = regexp.MustCompile(`<xm:f>[^<]*</xm:f>`)
	dateAxisAttr = regexp.MustCompile(`\sdateAxis="[^"]*"`)
	breakLists   = map[bool]*regexp.Regexp{false: element("rowBreaks"), true: element("colBreaks")}
	breakEl      = element("brk")
	manualCount  = regexp.MustCompile(`\smanualBreakCount="\d+"`)
	manualBreak  = regexp.MustCompile(`\sman="(?:1|true)"`)
	scenarioEl   = element("scenario")
	inputCellsEl = element("inputCells")
	scenariosEl  = regexp.MustCompile(`(?s)<scenarios\b[^>]*>.*?</scenarios>`)
	openTags     = regexp.MustCompile(`<[^/!?][^>]*>`)
	webExtEl     = element("webExtension")
	controlTag   = regexp.MustCompile(`<controlPr\b[^>]*>`)
	cellsAnchor  = regexp.MustCompile(`(?s)<anchor\b[^>]*>.*?</anchor>`)
	dataTableF   = regexp.MustCompile(`<f\b[^>]*\st="dataTable"[^>]*>`)

	// rangeEls are the elements of a sheet that are about the cells of one
	// attribute (or, in Excel 2010's list, of the xm:sqref in them), and go
	// with them; gone tells whether they do when the cells are deleted.
	rangeEls = []struct {
		re    *regexp.Regexp
		attr  string
		stays bool // deleted cells leave it as it was, as Excel does
	}{
		{element("protectedRange"), "sqref", false},
		{element("ignoredError"), "sqref", false},
		{element("cellWatch"), "r", true},
		{inputCellsEl, "r", false},
		{sortByEl, "ref", false},
		{element("cellSmartTags"), "r", false},
		{element("webPublishItem"), "sourceRef", true},
	}
	// Lists that may be left with nothing in them, inner ones first.
	emptyLists = []*regexp.Regexp{
		regexp.MustCompile(`(?s)<scenario\b[^>]*>\s*</scenario>`),
		regexp.MustCompile(`(?s)<((?:\w+:)?)(?:scenarios|protectedRanges|ignoredErrors|cellWatches|rowBreaks|colBreaks|smartTags)\b[^>]*>\s*</(?:\w+:)?(?:scenarios|protectedRanges|ignoredErrors|cellWatches|rowBreaks|colBreaks|smartTags)>`),
		regexp.MustCompile(`(?s)<sortState\b[^>]*>\s*</sortState>`),
		regexp.MustCompile(`(?s)<x14:sparklineGroups\b[^>]*>\s*</x14:sparklineGroups>`),
		regexp.MustCompile(`(?s)<ext\b[^>]*>\s*</ext>`),
	}
	followed = [][]byte{[]byte("sparkline"), []byte("brk"), []byte("protectedRange"), []byte("ignoredError"), []byte("cellWatch"), []byte("inputCells"),
		[]byte("sort"), []byte("cellSmartTags"), []byte("webPublishItem"), []byte("webExtension"), []byte("dataRef"), []byte("controlPr"), []byte("anchor")}
)

// sheet brings a worksheet's part up to date (see tail).
func (w *follower) sheet(b []byte) []byte {
	i := bytes.LastIndex(b, []byte("</sheetData>"))
	if i < 0 {
		if i = bytes.LastIndex(b, []byte("<sheetData")); i < 0 {
			return b
		}
	}
	head, was := w.dataTables(b[:i]), b[i:]
	if w.columns != 0 && bytes.Contains(head, []byte(` spans="`)) {
		head = rowTag.ReplaceAllFunc(head, func(tag []byte) []byte {
			return spansAttr.ReplaceAllFunc(tag, func(attr []byte) []byte {
				_, tail, ok := strings.Cut(string(attr), ":")
				if ok {
					if last, err := strconv.Atoi(strings.TrimSuffix(tail, `"`)); err == nil && last < w.columns {
						return attr
					}
				}
				return nil
			})
		})
	}
	now := w.tail(customViews.ReplaceAllFunc(was, w.viewFilters))
	if len(head) == i && bytes.Equal(now, was) {
		return append(head, now...)
	}
	return append(append(make([]byte, 0, len(head)+len(now)), head...), now...)
}

// tail brings what follows a sheet's rows up to date, but for what each
// editor moves itself: merged cells, links, the filter, conditional formats
// and validations.
func (w *follower) tail(t []byte) []byte {
	if w == nil || len(w.steps) == 0 {
		return t
	}
	any := false
	for _, k := range followed {
		any = any || bytes.Contains(t, k)
	}
	if !any {
		return t
	}
	t = sparkGroup.ReplaceAllFunc(t, w.sparkEdits)
	t = w.controlAnchors(t)
	if w.objectsOnly() {
		return cleanLists(t)
	}
	for cols, re := range breakLists {
		t = re.ReplaceAllFunc(t, func(list []byte) []byte { return w.breaks(list, cols) })
	}
	for _, k := range rangeEls {
		t = k.re.ReplaceAllFunc(t, func(el []byte) []byte {
			open := openTag.Find(el)
			sq, ok := attrOf(open, k.attr)
			if !ok {
				if m := xmSqrefEl.FindSubmatch(el); m != nil {
					now, ok := w.ranges(string(m[2]))
					if !ok {
						return nil
					}
					return xmSqrefEl.ReplaceAll(el, []byte("${1}"+now+"${3}"))
				}
				return el
			}
			now, ok := w.ranges(sq)
			switch {
			case !ok && k.stays:
				return el
			case !ok:
				return nil
			case now == sq:
				return el
			}
			return append(setAttrOf(open, k.attr, now), el[len(open):]...)
		})
	}
	t = scenarioEl.ReplaceAllFunc(t, func(el []byte) []byte {
		open := openTag.Find(el)
		return append(setAttrOf(open, "count", strconv.Itoa(len(inputCellsEl.FindAll(el, -1)))), el[len(open):]...)
	})
	for _, k := range []struct{ el, attr string }{{"scenarios", "sqref"}, {"sortState", "ref"}} {
		t = regexp.MustCompile(`<`+k.el+`\b[^>]*>`).ReplaceAllFunc(t, func(tag []byte) []byte {
			if sq, ok := attrOf(tag, k.attr); ok {
				if now, ok := w.ranges(sq); ok {
					return setAttrOf(tag, k.attr, now)
				}
			}
			return tag
		})
	}
	// Which scenario is chosen is told by its place among those left.
	t = scenariosEl.ReplaceAllFunc(t, func(el []byte) []byte {
		open, n := openTag.Find(el), len(scenarioEl.FindAll(el, -1))
		now := open
		for _, a := range []string{"current", "show"} {
			if v, ok := attrOf(now, a); ok {
				if i, err := strconv.Atoi(v); err == nil && i >= n {
					now = setAttrOf(now, a, "0")
				}
			}
		}
		return append(bytes.Clone(now), el[len(open):]...)
	})
	t = dataRefTag.ReplaceAllFunc(t, w.source)
	t = webExtEl.ReplaceAllFunc(t, w.xmFormulas)
	t = controlTag.ReplaceAllFunc(t, func(tag []byte) []byte {
		for _, a := range []string{"linkedCell", "listFillRange", "cf"} {
			if f, ok := attrOf(tag, a); ok && (a != "cf" || strings.ContainsAny(f, "!$")) {
				if now := w.formula(f); now != f {
					tag = setAttrOf(tag, a, now)
				}
			}
		}
		return tag
	})
	return cleanLists(t)
}

func cleanLists(t []byte) []byte {
	for _, re := range emptyLists {
		t = re.ReplaceAll(t, nil)
	}
	return emptyExtLst.ReplaceAll(t, nil)
}

func (w *follower) xmFormulas(el []byte) []byte {
	return xmFEl.ReplaceAllFunc(el, func(m []byte) []byte { return rewriteGroup(xmFEl, m, w.formula) })
}

// sparklines moves a group's sparklines with their cells, and what they
// draw; one whose cell is gone goes, and one whose data is gone stays empty.
func (w *follower) sparklines(group []byte) []byte {
	left := 0
	drawn := func(el []byte) []byte {
		return xmFWhole.ReplaceAllFunc(w.xmFormulas(el), func(f []byte) []byte {
			if bytes.Contains(f, []byte(refError)) {
				return nil
			}
			return f
		})
	}
	at := bytes.Index(group, []byte("<x14:sparklines"))
	if at < 0 {
		return group
	}
	head, body := group[:at], group[at:]
	body = sparkOne.ReplaceAllFunc(body, func(el []byte) []byte {
		if m := xmSqrefEl.FindSubmatch(el); m != nil {
			now, ok := w.rangesOf(string(m[2]), true)
			if !ok {
				return nil
			}
			el = xmSqrefEl.ReplaceAll(el, []byte("${1}"+now+"${3}"))
		}
		left++
		return drawn(el)
	})
	if left == 0 {
		return nil
	}
	had := bytes.Contains(head, []byte("<xm:f>"))
	if head = drawn(head); had && !bytes.Contains(head, []byte("<xm:f>")) {
		head = dateAxisAttr.ReplaceAll(head, nil) // its dates are gone
	}
	return append(append([]byte{}, head...), body...)
}

// breaks moves page breaks with the row or column after each, which begins
// a page; a break before a deleted one goes with it.
func (w *follower) breaks(list []byte, cols bool) []byte {
	n, manual := 0, 0
	seen := map[int]bool{}
	list = breakEl.ReplaceAllFunc(list, func(el []byte) []byte {
		id, _ := attrOf(el, "id")
		if v, err := strconv.Atoi(id); err == nil {
			now, ok := w.line(v+1, cols)
			if !ok || now < 2 || seen[now] {
				return nil
			}
			seen[now] = true
			el = setAttrOf(el, "id", strconv.Itoa(now-1))
		}
		n++
		if manualBreak.Match(el) {
			manual++
		}
		return el
	})
	open := openTag.Find(list)
	now := countAttr.ReplaceAll(open, []byte(` count="`+strconv.Itoa(n)+`"`))
	now = manualCount.ReplaceAll(now, []byte(` manualBreakCount="`+strconv.Itoa(manual)+`"`))
	return append(append([]byte{}, now...), list[len(open):]...)
}

// anchorMode is what a drawn object does when cells move.
type anchorMode uint8

const (
	anchorSizes anchorMode = iota // both its corners go with their cells
	anchorMoves                   // it goes with its first cell, and keeps its size
	anchorFixed
)

var (
	drawnAnchor  = regexp.MustCompile(`(?s)<(?:\w+:)?(?:twoCell|oneCell)Anchor\b[^>]*>.*?</(?:\w+:)?(?:twoCell|oneCell)Anchor>`)
	alternate    = regexp.MustCompile(`(?s)<(?:\w+:)?AlternateContent\b[^>]*>\s*<(?:\w+:)?Choice\b[^>]*>\s*</(?:\w+:)?Choice>\s*(?:<(?:\w+:)?Fallback\b[^>]*/>|<(?:\w+:)?Fallback\b[^>]*>\s*</(?:\w+:)?Fallback>)?\s*</(?:\w+:)?AlternateContent>`)
	cornerEl     = regexp.MustCompile(`(?s)<(?:\w+:)?(from|to)\b[^>]*>.*?</(?:\w+:)?(?:from|to)>`)
	cornerNumber = regexp.MustCompile(`(<(?:\w+:)?(col|colOff|row|rowOff)\b[^>]*>)\s*(-?\d+)\s*(</)`)
	cameraRange  = regexp.MustCompile(`(\scellRange=")([^"]*)(")`)
)

// corner moves one side of an anchor: a 0-based row or column, and how far
// into it. A deleted one is the start of what came to its place.
func (w *follower) corner(at, off int, cols bool) (int, int, bool) {
	now, ok := w.line(at+1, cols)
	if !ok {
		off = 0
	}
	return now - 1, off, ok
}

// sides moves an anchor's corners along one direction; false when all of it
// was deleted.
func (w *follower) sides(from, to [2]int, cols bool, mode anchorMode) (f, t [2]int, ok bool) {
	if mode == anchorFixed {
		return from, to, true
	}
	var in, out bool
	f[0], f[1], in = w.corner(from[0], from[1], cols)
	if mode == anchorMoves {
		return f, [2]int{to[0] + f[0] - from[0], to[1]}, true
	}
	t[0], t[1], out = w.corner(to[0], to[1], cols)
	return f, t, in || out && t[1] != 0 || f[0] != t[0]
}

func cornerIndex(name string) (dir, part int) {
	if strings.HasPrefix(name, "col") {
		dir = 1
	}
	if strings.HasSuffix(name, "Off") {
		part = 1
	}
	return
}

func readAnchor(el []byte, mode anchorMode) (anchorPosition, anchorMode) {
	var at anchorPosition
	two := false
	for _, c := range cornerEl.FindAllSubmatch(el, 2) {
		k := 0
		if string(c[1]) == "to" {
			k, two = 1, true
		}
		for _, m := range cornerNumber.FindAllSubmatch(c[0], -1) {
			dir, part := cornerIndex(string(m[2]))
			at[k][dir][part], _ = strconv.Atoi(string(m[3]))
		}
	}
	if !two {
		mode = anchorMoves
	}
	return at, mode
}

func drawingPlace(el []byte) (anchorPosition, anchorMode) {
	mode := anchorSizes
	switch v, _ := tagAttr(openTag.Find(el), "editAs"); v {
	case "oneCell":
		mode = anchorMoves
	case "absolute":
		mode = anchorFixed
	}
	return readAnchor(el, mode)
}

func writeAnchor(el []byte, now anchorPosition) []byte {
	done := map[string]bool{}
	return cornerEl.ReplaceAllFunc(el, func(c []byte) []byte {
		which := string(cornerEl.FindSubmatch(c)[1])
		if done[which] {
			return c
		}
		done[which] = true
		k := map[string]int{"from": 0, "to": 1}[which]
		return cornerNumber.ReplaceAllFunc(c, func(m []byte) []byte {
			g := cornerNumber.FindSubmatch(m)
			dir, part := cornerIndex(string(g[2]))
			return []byte(string(g[1]) + strconv.Itoa(max(0, now[k][dir][part])) + string(g[4]))
		})
	})
}

func (w *follower) anchor(el []byte, mode anchorMode) ([]byte, bool) {
	at, mode := readAnchor(el, mode)
	now, stays := w.position(at, mode)
	if now == at {
		return el, stays
	}
	return writeAnchor(el, now), stays
}

// anchors moves the objects of a drawing with the cells they lie over.
func (w *follower) anchors(b []byte) []byte {
	if w == nil || !w.linesMoved() {
		return b
	}
	gone := false
	b = drawnAnchor.ReplaceAllFunc(b, func(el []byte) []byte {
		at, mode := drawingPlace(el)
		now, stays := w.position(at, mode)
		if !stays {
			gone = true
			return nil
		}
		if now == at {
			return el
		}
		return writeAnchor(el, now)
	})
	if gone {
		b = alternate.ReplaceAll(b, nil)
	}
	return b
}

func (w *follower) linesMoved() bool {
	for _, s := range w.steps {
		if s.lines || s.objects != nil {
			return true
		}
	}
	return false
}

// controls moves the form controls of a sheet's old drawing (VML), and the
// cells they are linked to; its notes are moved with the notes.
func (w *follower) controls(b []byte) []byte {
	return noteShape.ReplaceAllFunc(canonicalVML(b), func(sh []byte) []byte {
		if noteType.Match(sh) {
			return sh
		}
		if !w.objectsOnly() {
			sh = controlVML.ReplaceAllFunc(sh, func(m []byte) []byte { return rewriteGroup(controlVML, m, w.formula) })
		}
		// Unlike elsewhere, these say what the control does not do.
		off := func(name string) bool {
			m := regexp.MustCompile(`(?i)<x:` + name + `\s*(?:/>|>\s*(\w*)\s*<)`).FindSubmatch(sh)
			return m != nil && !strings.EqualFold(string(m[1]), "false")
		}
		mode := anchorSizes
		switch {
		case off("MoveWithCells"):
			mode = anchorFixed
		case off("SizeWithCells"):
			mode = anchorMoves
		}
		gone := false
		sh = anchorEl.ReplaceAllFunc(sh, func(a []byte) []byte {
			parts := strings.Split(string(anchorEl.FindSubmatch(a)[1]), ",")
			if len(parts) != 8 {
				return a
			}
			var v [8]int
			for i, p := range parts {
				n, err := strconv.Atoi(strings.TrimSpace(p))
				if err != nil {
					return a
				}
				v[i] = n
			}
			was := v
			at := anchorPosition{{{v[2], v[3]}, {v[0], v[1]}}, {{v[6], v[7]}, {v[4], v[5]}}}
			now, ok := w.position(at, mode)
			gone = gone || !ok
			for i, corner := range now {
				v[4*i], v[4*i+1], v[4*i+2], v[4*i+3] = corner[1][0], corner[1][1], corner[0][0], corner[0][1]
			}
			if v == was {
				return a
			}
			return []byte("<x:Anchor>" + strings.Trim(strings.ReplaceAll(fmt.Sprint(v), " ", ", "), "[]") + "</x:Anchor>")
		})
		if gone {
			return nil
		}
		return sh
	})
}

var (
	dataRefTag  = regexp.MustCompile(`<(?:\w+:)?dataRef\b[^>]*>`)
	sourceTag   = regexp.MustCompile(`<(?:\w+:)?(?:worksheetSource|rangeSet)\b[^>]*>`)
	locationTag = regexp.MustCompile(`<(?:\w+:)?location\b[^>]*>`)
	paramCell   = regexp.MustCompile(`(<(?:\w+:)?parameter\b[^>]*?\scell=")([^"]*)(")`)
	pivotOf     = regexp.MustCompile(`(?s)(<(?:\w+:)?pivotSource\b[^>]*>\s*<(?:\w+:)?name>)([^<]*)(</(?:\w+:)?name>)`)
	xmlCellTag  = regexp.MustCompile(`<(?:\w+:)?singleXmlCell\b[^>]*>`)
	viewFilter  = element("nsvFilter")
	viewColumn  = element("columnFilter")
	viewRule    = element("sortRule")
)

// source moves the cells a pivot table reads, told by a sheet and a range
// apart. One whose cells or sheet are gone keeps saying what it read, as in
// Excel; and a consolidation's range stays as it was entered, its sheet's
// name alone following.
func (w *follower) source(tag []byte) []byte {
	if bytes.Contains(tag, []byte(" r:id=")) {
		return tag // in another workbook
	}
	sheet, ok := attrOf(tag, "sheet")
	if !ok {
		return tag
	}
	ref, ranged := attrOf(tag, "ref")
	of := &follower{home: sheet}
	for _, s := range w.steps {
		if !s.moved {
			s.cells = s.refs // over a table's rows, it takes in those the table gets
		}
		of.add(s)
	}
	if ranged && ref != "" && !bytes.Contains(tag, []byte("dataRef")) {
		if now, ok := of.ranges(ref); ok && now != ref {
			tag = setAttrOf(tag, "ref", now)
		}
	}
	if now := of.now(); now != sheet {
		tag = setAttrOf(tag, "sheet", now)
	}
	return tag
}

// partHomes tells which sheet each part belongs to that sheets are drawn
// with, by lower-cased name: drawings, controls, pivot tables and the like.
func (p *pkg) partHomes(sheets map[string]string) map[string]string {
	homes := map[string]string{}
	for sheet, part := range sheets {
		var walk func(part string, deep int)
		walk = func(part string, deep int) {
			dir := path.Dir(part)
			name := path.Join(dir, "_rels", path.Base(part)+".rels")
			if p.files[strings.ToLower(name)] == nil {
				return
			}
			rels, err := p.rels(name, dir)
			if err != nil {
				return
			}
			for _, r := range rels {
				k := strings.ToLower(r.Target)
				if _, seen := homes[k]; seen || strings.EqualFold(r.Target, part) || p.files[k] == nil {
					continue
				}
				homes[k] = sheet
				if deep > 0 {
					walk(r.Target, deep-1)
				}
			}
		}
		walk(part, 1)
	}
	return homes
}

// followsPart tells whether a part that is no sheet, table or note may name
// cells, so that others are copied as they are.
func followsPart(name string) bool {
	low := strings.ToLower(name)
	_, re := elsewhere(name)
	return re != nil || strings.HasPrefix(low, "xl/pivottables/") || low == "xl/connections.xml" ||
		low == liveData || strings.HasPrefix(low, "xl/namedsheetviews/") || strings.HasPrefix(low, "xl/tables/tablesinglecells")
}

// part brings a part that is no sheet, table or note up to date. drawn is
// whether the objects of a drawing are to be moved too (the full editor
// moves them as it goes, with those it adds).
func (w *follower) part(name string, b []byte, drawn bool) []byte {
	if w == nil || len(w.steps) == 0 {
		return b
	}
	if w.objectsOnly() {
		if _, re := elsewhere(name); re == controlVML {
			return w.controls(b)
		}
		return b
	}
	b = plainTags(b)
	low := strings.ToLower(name)
	each := func(re *regexp.Regexp) {
		b = re.ReplaceAllFunc(b, func(m []byte) []byte { return rewriteGroup(re, m, w.formula) })
	}
	switch _, re := elsewhere(name); {
	case re == chartFormula:
		b = pivotOf.ReplaceAllFunc(b, func(m []byte) []byte {
			return rewriteGroup(pivotOf, m, w.pivotName)
		})
	case re == shapeText:
		each(shapeText)
		each(cameraRange)
		if drawn {
			b = w.anchors(b)
		}
	case re == controlVML:
		b = w.controls(b)
	case re == controlAttr:
		each(controlAttr)
	case re == pivotSource:
		b = sourceTag.ReplaceAllFunc(b, w.source)
	case strings.HasPrefix(low, "xl/pivottables/"):
		b = locationTag.ReplaceAllFunc(b, func(tag []byte) []byte {
			if ref, ok := attrOf(tag, "ref"); ok {
				if now, ok := w.ranges(ref); ok {
					return setAttrOf(tag, "ref", now)
				}
			}
			return tag
		})
	case low == "xl/connections.xml":
		each(paramCell)
	case strings.HasPrefix(low, "xl/tables/tablesinglecells"):
		b = xmlCellTag.ReplaceAllFunc(b, func(tag []byte) []byte {
			if ref, ok := attrOf(tag, "r"); ok {
				if now, ok := w.ranges(ref); ok {
					return setAttrOf(tag, "r", now)
				}
			}
			return tag
		})
	case strings.HasPrefix(low, "xl/namedsheetviews/"):
		b = viewFilter.ReplaceAllFunc(b, func(el []byte) []byte {
			open := openTag.Find(el)
			ref, ok := attrOf(open, "ref")
			if !ok {
				return el
			}
			was, err := grid.ParseRange(ref)
			if err != nil {
				return el
			}
			now, ok := w.place(was)
			if !ok {
				return nil
			}
			rest := el[len(open):]
			for _, re := range []*regexp.Regexp{viewColumn, viewRule} {
				rest = re.ReplaceAllFunc(rest, func(c []byte) []byte { return w.column(c, was, now) })
			}
			return append(setAttrOf(open, "ref", now.String()), rest...)
		})
	}
	return b
}

// liveData is the part that lists the cells live data (RTD) goes to.
const liveData = "xl/volatiledependencies.xml"

var (
	liveCell  = element("tr")
	liveEmpty = []*regexp.Regexp{ // a topic, a server and a kind with no cells left
		regexp.MustCompile(`(?s)<((?:\w+:)?)tp\b[^>]*>(?:\s*<(?:\w+:)?(?:v|stp)\b[^>]*>[^<]*</(?:\w+:)?(?:v|stp)>|\s*<(?:\w+:)?(?:v|stp)\b[^>]*/>)*\s*</(?:\w+:)?tp>`),
		regexp.MustCompile(`<(?:\w+:)?main\b[^>]*>\s*</(?:\w+:)?main>`),
		regexp.MustCompile(`<(?:\w+:)?volType\b[^>]*>\s*</(?:\w+:)?volType>`),
	}
)

// liveCells moves the cells live data goes to, each told by its sheet's id in
// the workbook (wb is its part as opened). One deleted keeps its address:
// Excel makes the list again. Those of a sheet deleted go with it.
func (w *follower) liveCells(b, wb []byte) []byte {
	names := map[string]string{}
	wb, _ = unprefix(wb)
	for _, m := range sheetEl.FindAll(wb, -1) {
		id, _ := tagAttr(m, "sheetId")
		name, _ := tagAttr(m, "name")
		names[id] = html.UnescapeString(name)
	}
	gone := false
	b = liveCell.ReplaceAllFunc(b, func(tag []byte) []byte {
		id, _ := attrOf(tag, "s")
		ref, ok := attrOf(tag, "r")
		if !ok || names[id] == "" {
			return tag
		}
		of := &follower{home: names[id], steps: w.steps}
		if now, ok := of.ranges(ref); ok {
			return setAttrOf(tag, "r", now)
		}
		if _, ok := of.place(grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}); !ok {
			gone = true
			return nil
		}
		return tag
	})
	if gone {
		for _, re := range liveEmpty {
			b = re.ReplaceAll(b, nil)
		}
	}
	return b
}

// oleSize is the part of a workbook shown when embedded in a document.
var oleSize = regexp.MustCompile(`<oleSize\b[^>]*?(?:/>|>\s*</oleSize>)`)

// asOpened puts back what excelize loses or does its own way of the workbook's
// parts: how much of it shows when embedded, and the cells of live data.
func (pt *patches) asOpened(list []zipPart, wbPath string) {
	var p *pkg
	for i, zp := range list {
		live := strings.ToLower(zp.name) == liveData
		if !live && (zp.name != wbPath || !oleSize.Match(zp.data)) || pt.opened == nil {
			continue
		}
		if p == nil {
			var err error
			if p, _, err = openPkg(pt.opened); err != nil {
				return
			}
		}
		was, _, _, err := p.workbookParts()
		if err != nil {
			return
		}
		wb, err := p.read(was)
		if err != nil {
			return
		}
		if live {
			if b, err := p.read(zp.name); err == nil {
				list[i].data = pt.book.liveCells(b, wb)
			}
		} else if el := oleSize.Find(wb); el != nil {
			list[i].data = oleSize.ReplaceAllLiteral(zp.data, el)
		}
	}
}

// pivotName follows the sheet in the name a pivot chart knows its table by
// ([Book.xlsx]Sheet!PivotTable1).
func (w *follower) pivotName(f string) string {
	i, j := strings.Index(f, "]"), strings.LastIndex(f, "!")
	if j <= i {
		return f
	}
	sheet := (&follower{home: strings.Trim(f[i+1:j], "'"), steps: w.steps}).now()
	return f[:i+1] + sheet + f[j:]
}

// column moves the column (colId) a filter's element is about, counted from
// the first of the filter's range as it was, now at now; nil when it is gone.
func (w *follower) column(el []byte, was, now grid.Range) []byte {
	open := openTag.Find(el)
	id, ok := attrOf(open, "colId")
	n, err := strconv.Atoi(id)
	if !ok || err != nil {
		return el
	}
	at, ok := w.place(grid.Range{R1: was.R1, C1: was.C1 + n, R2: was.R2, C2: was.C1 + n})
	if !ok {
		return nil
	}
	return append(setAttrOf(open, "colId", strconv.Itoa(at.C1-now.C1)), el[len(open):]...)
}

// dataTables moves the input cells of what-if data tables. (The cells they
// fill move as an array formula's do.)
func (w *follower) dataTables(b []byte) []byte {
	if w == nil || len(w.steps) == 0 || !bytes.Contains(b, []byte(`"dataTable"`)) {
		return b
	}
	return dataTableF.ReplaceAllFunc(b, func(tag []byte) []byte {
		for i, a := range []string{"r1", "r2"} {
			ref, ok := attrOf(tag, a)
			if !ok {
				continue
			}
			if now, ok := w.ranges(ref); ok {
				tag = setAttrOf(tag, a, now)
			} else {
				// Excel's mark for an input cell that was deleted.
				del := fmt.Sprintf(` del%d="1"`, i+1)
				tag = bytes.Replace(tag, []byte(` t="dataTable"`), []byte(` t="dataTable"`+del), 1)
			}
		}
		return tag
	})
}

// The full editor.

// follow notes an edit for what names cells outside the grid.
func (e *Editor) follow(s followStep) {
	if e.patches.follow == nil {
		return
	}
	e.patches.book.add(s)
	for _, w := range e.patches.follow {
		w.add(s)
	}
}

// startFollowing takes note of the sheets as opened (in data).
func (e *Editor) startFollowing(data []byte) {
	e.patches.follow = map[string]*follower{}
	e.patches.sorted = sortedFilters(data, e.wb)
	e.patches.opened = data
	for _, name := range e.f.GetSheetList() {
		e.patches.follow[name] = &follower{home: name}
	}
}

var (
	customViews = regexp.MustCompile(`(?s)<customSheetViews\b[^>]*>.*?</customSheetViews>`)
	filterClose = regexp.MustCompile(`(?s)<autoFilter\b([^>]*?)(?:/>|>(.*?)</autoFilter>)`)
)

// viewFilters moves the filters of a sheet's custom views.
func (w *follower) viewFilters(views []byte) []byte {
	return filterEl.ReplaceAllFunc(views, func(el []byte) []byte {
		open := openTag.Find(el)
		ref, _ := attrOf(open, "ref")
		was, err := grid.ParseRange(ref)
		if err != nil {
			return el
		}
		now, ok := w.place(was)
		if !ok {
			return nil
		}
		rest := filterColumnEl.ReplaceAllFunc(el[len(open):], func(c []byte) []byte { return w.column(c, was, now) })
		return append(setAttrOf(open, "ref", now.String()), rest...)
	})
}

// sortedFilter is what a sheet's filter says that excelize does not keep: how
// the rows under it were last sorted, which Excel shows on its buttons, and the
// whole of what is chosen in it (a button hidden, dates chosen by a script in
// Excel for Mac, which stand in an extension).
type sortedFilter struct {
	ref   grid.Range
	state []byte
	cols  []byte // its filterColumn elements, nil for none
}

func sortedFilters(data []byte, wb *grid.Workbook) map[string]sortedFilter {
	out := map[string]sortedFilter{}
	var p *pkg
	var parts map[string]string
	for _, s := range wb.Sheets {
		if s.Filter.R1 == 0 {
			continue
		}
		if p == nil {
			zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
			if err != nil {
				return out
			}
			p = &pkg{files: map[string]*zip.File{}}
			for _, f := range zr.File {
				p.files[strings.ToLower(f.Name)] = f
			}
			if _, _, parts, err = p.workbookParts(); err != nil {
				return out
			}
		}
		b, err := p.readSized(parts[s.Name])
		if err != nil {
			continue
		}
		_, tail := outsideCells(b)
		if el := filterEl.Find(customViews.ReplaceAll(tail, nil)); el != nil {
			was := sortedFilter{ref: s.Filter, state: bytes.Clone(sortStateEl.Find(el)), cols: bytes.Join(filterColumnEl.FindAll(el, -1), nil)}
			if was.state != nil || len(was.cols) > 0 {
				out[s.Name] = was
			}
		}
	}
	return out
}

// bareTag are the elements whose own attributes excelize drops: which scenario
// was shown and the cells of its results, how data is consolidated.
var bareTag = regexp.MustCompile(`<(scenarios|dataConsolidate)>`)

// wholeTags puts the attributes of those back, as the file opened has them.
func (pt *patches) wholeTags(b []byte, sheet string) []byte {
	w := pt.follow[sheet]
	i := bytes.LastIndex(b, []byte("sheetData>"))
	if w == nil || i < 0 || !bareTag.Match(b[i:]) {
		return b
	}
	p, parts, err := pt.openedPkg()
	if err != nil {
		return b
	}
	was, err := p.readSized(parts[w.home])
	if err != nil {
		return b
	}
	_, tail := outsideCells(was)
	now := bareTag.ReplaceAllFunc(b[i:], func(tag []byte) []byte {
		name := string(bareTag.FindSubmatch(tag)[1])
		for _, m := range openTags.FindAll(tail, -1) {
			if rest, ok := bytes.CutPrefix(m, []byte("<"+name)); ok && (rest[0] == ' ' || rest[0] == '/' || rest[0] == '>') {
				return append(bytes.TrimRight(bytes.TrimSuffix(bytes.Clone(m), []byte(">")), "/ "), '>')
			}
		}
		return tag
	})
	return append(b[:i:i], now...)
}

// resorted puts back how a filter's rows were sorted, and what was chosen in
// it, when the filter is still the one it was.
func (w *follower) resorted(b []byte, was sortedFilter) []byte {
	now, ok := was.ref, true
	if w != nil {
		now, ok = w.place(was.ref)
	}
	if !ok {
		return b
	}
	done := false
	return filterClose.ReplaceAllFunc(b, func(el []byte) []byte {
		g := filterClose.FindSubmatch(el)
		ref, _ := attrOf(openTag.Find(el), "ref")
		if done || strings.ReplaceAll(ref, "$", "") != now.String() || bytes.Contains(el, []byte("<sortState")) {
			return el
		}
		done = true
		cols := g[2]
		if len(was.cols) > 0 {
			cols = was.cols
			if w != nil {
				cols = filterColumnEl.ReplaceAllFunc(cols, func(c []byte) []byte { return w.column(c, was.ref, now) })
			}
		}
		return []byte("<autoFilter" + string(g[1]) + ">" + string(cols) + string(was.state) + "</autoFilter>")
	})
}

// drawingPart finds the drawing of a sheet, in the package as excelize holds
// it.
func (e *Editor) drawingPart(sheet string) string {
	part, ws, err := e.worksheetPart(sheet)
	if err != nil || ws.FieldByName("Drawing").IsNil() {
		return ""
	}
	id := ws.FieldByName("Drawing").Elem().FieldByName("RID").String()
	for _, r := range e.partRels(part) {
		if r.ID == id {
			return r.Target
		}
	}
	return ""
}

// moveDrawn moves the objects drawn on a sheet for one edit of its lines, at
// once: the session may draw more later, which stay where they are put.
func (e *Editor) moveDrawn(sheet string, s followStep) error {
	part := e.drawingPart(sheet)
	if part == "" {
		return nil
	}
	if d, ok := e.f.beside().Drawings.Load(part); ok && d != nil {
		b, err := xml.Marshal(d)
		if err != nil {
			return err
		}
		e.f.beside().Pkg.Store(part, append([]byte(xml.Header), b...))
		e.f.beside().Drawings.Delete(part) // read again when it is next drawn on
	}
	if b, ok := e.f.beside().Pkg.Load(part); ok {
		w := &follower{home: sheet, steps: []followStep{s}}
		drawn := b.([]byte)
		if s.objects != nil {
			drawn = w.drawObjects(drawn, s.objects, &e.warnings)
		} else {
			drawn = w.anchors(plainTags(drawn))
		}
		e.f.beside().Pkg.Store(part, drawn)
	}
	return nil
}

// unseen runs an edit of a sheet's lines with its filter and its drawing out
// of excelize's sight: it moves some of what they say, and stumbles over a
// filter whose first column goes. s is that edit.
func (e *Editor) unseen(sheet string, s followStep, op func() error) error {
	_, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return err
	}
	hold := func(name string) func() {
		f := ws.FieldByName(name)
		if f.IsNil() {
			return func() {}
		}
		was := reflect.ValueOf(f.Interface())
		f.SetZero()
		return func() { f.Set(was) }
	}
	drawing, filter := hold("Drawing"), hold("AutoFilter")
	err = op()
	drawing()
	filter()
	if err != nil {
		return err
	}
	if s.lines {
		if err := e.moveDrawn(sheet, s); err != nil {
			return err
		}
	}
	af := ws.FieldByName("AutoFilter")
	if af.IsNil() {
		return nil
	}
	was, err := grid.ParseRange(strings.ReplaceAll(af.Elem().FieldByName("Ref").String(), "$", ""))
	if err != nil {
		return nil
	}
	w := &follower{home: sheet, steps: []followStep{s}}
	now, ok := w.place(was)
	if _, head := w.place(grid.Range{R1: was.R1, C1: was.C1, R2: was.R1, C2: was.C2}); !ok || !head {
		// The filter goes with its header row; what it hid shows again.
		af.SetZero()
		if !ok {
			now = was // its columns went, and its rows are still there
			_, ok = w.line(was.R1, false)
		}
		if ok {
			e.showHeld(ws, now, head || now == was)
		}
		return nil
	}
	af.Elem().FieldByName("Ref").SetString(now.String())
	cols := af.Elem().FieldByName("FilterColumn")
	kept := reflect.MakeSlice(cols.Type(), 0, cols.Len())
	for i := 0; i < cols.Len(); i++ {
		c := cols.Index(i)
		id := c.Elem().FieldByName("ColID")
		at, ok := w.place(grid.Range{R1: was.R1, C1: was.C1 + int(id.Int()), R2: was.R2, C2: was.C1 + int(id.Int())})
		if !ok {
			continue
		}
		id.SetInt(int64(at.C1 - now.C1))
		kept = reflect.Append(kept, c)
	}
	if cols.Len() > 0 && kept.Len() == 0 {
		e.showHeld(ws, now, true)
	}
	cols.Set(kept)
	return nil
}

// showHeld unhides a filter's rows, below its header row if r has it (headed).
func (e *Editor) showHeld(ws reflect.Value, r grid.Range, headed bool) {
	rows := e.f.sheetData(ws).FieldByName("Row")
	if headed {
		r.R1++
	}
	for i := 0; i < rows.Len(); i++ {
		if n := int(rows.Index(i).FieldByName("R").Int()); n >= r.R1 && n <= r.R2 {
			rows.Index(i).FieldByName("Hidden").SetBool(false)
		}
	}
}
