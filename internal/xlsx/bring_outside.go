package xlsx

import (
	"bytes"
	"crypto/sha256"
	"fmt"
	"math"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What a sheet brought from another workbook has beside its cells: sizes, views,
// rules, links, and the parts it is drawn with.

// sheetKeeps are the elements of a sheet that come; what the others name is of
// their own workbook.
var sheetKeeps = map[string]bool{"sheetPr": true, "dimension": true, "sheetViews": true, "sheetFormatPr": true, "cols": true, "sheetData": true,
	"sheetProtection": true, "protectedRanges": true, "scenarios": true, "autoFilter": true, "sortState": true, "mergeCells": true,
	"conditionalFormatting": true, "dataValidations": true, "hyperlinks": true, "printOptions": true, "pageMargins": true, "pageSetup": true,
	"headerFooter": true, "rowBreaks": true, "colBreaks": true, "ignoredErrors": true, "drawing": true, "legacyDrawing": true,
	"legacyDrawingHF": true, "picture": true, "controls": true, "AlternateContent": true, "tableParts": true, "extLst": true}

// relKeeps are the kinds of parts that come with a sheet, by the end of their
// type; relSaid names those that do not and are said here.
var (
	relKeeps = []string{"/drawing", "/vmlDrawing", "/comments", "/threadedComment", "/table", "/hyperlink", "/printerSettings", "/image", "/ctrlProp",
		"/chart", "/chartEx", "/chartStyle", "/chartColorStyle", "/chartUserShapes", "/themeOverride", "/hdphoto", "/svg"}
	relSaid = map[string]string{"/oleObject": "embedded object", "/package": "embedded object", "/control": "ActiveX control", "/slicer": "slicer", "/timeline": "timeline"}
)

// unknownPart is what a sheet is related to in a way not known here.
const unknownPart = "other part"

const noSheetModule = "the sheet's VBA code name stays with the original; no VBA module is copied"

func relKind(r xRel) string { return r.Type[strings.LastIndexByte(r.Type, '/'):] }

// outside makes a sheet's elements but its rows this workbook's, and fills rels
// with what it is related to.
func (b *bringing) outside(x *node, rels *[]*node, part, to string) error {
	x.drop("xr:uid")
	x.keep(func(k *node) bool { return sheetKeeps[local(k.name)] })
	b.styles.colors(x)
	b.sizes(x)
	x.each(func(k *node) {
		if k.has("dxfId") {
			if i, err := strconv.Atoi(k.get("dxfId")); err == nil {
				k.set("dxfId", strconv.Itoa(b.styles.dxf(i)))
			}
		}
	})
	gone, err := b.related(rels, part, to, x.kid("hyperlinks"))
	if err != nil {
		return err
	}
	if p := x.kid("sheetPr"); p != nil && p.has("codeName") {
		p.drop("codeName")
		b.left = append(b.left, noSheetModule)
	}
	if v := x.kid("sheetViews"); v != nil {
		v.kids = v.kids[:min(len(v.kids), 1)]
		for _, k := range v.kids {
			k.drop("tabSelected")
			k.set("workbookViewId", "0")
			k.keep(func(s *node) bool { return !s.is("pivotSelection") && !s.is("extLst") })
		}
	}
	if err := b.outsideDates(x); err != nil { // before days of this workbook are put in
		return err
	}
	if err := b.condFormats(x); err != nil {
		return err
	}
	if err := b.validations(x); err != nil {
		return err
	}
	b.sparklines(x)
	b.links(x, gone)
	x.each(func(k *node) {
		if k.is("controlPr") {
			for _, a := range []string{"linkedCell", "listFillRange"} {
				if f := k.get(a); f != "" {
					if what, ok := b.comes(f); !ok {
						b.lose(lostControl, what, b.own)
						k.drop(a)
					} else {
						k.set(a, b.renamed(f))
					}
				}
			}
			b.macros = b.macros || k.get("macro") != ""
			k.drop("macro")
		}
		k.keep(func(e *node) bool {
			id := e.get("r:id")
			return id == "" || !gone[id]
		})
	})
	x.keep(func(k *node) bool {
		switch local(k.name) {
		case "extLst":
			k.keep(func(e *node) bool {
				return slices.ContainsFunc(e.kids, func(v *node) bool {
					return len(v.kids) > 0 && slices.Contains([]string{"conditionalFormattings", "dataValidations", "sparklineGroups", "ignoredErrors", "protectedRanges"}, local(v.name))
				})
			})
			return len(k.kids) > 0
		case "tableParts", "conditionalFormatting", "dataValidations", "hyperlinks", "controls":
			k.keep(func(e *node) bool { return !e.is("AlternateContent") || len(e.kids) > 0 && len(e.kids[0].kids) > 0 })
			if k.has("count") {
				k.set("count", strconv.Itoa(len(k.kids)))
			}
			return len(k.kids) > 0
		case "AlternateContent":
			full := false
			k.each(func(e *node) {
				full = full || (e.is("controls") || e.is("oleObjects")) && len(e.kids) > 0
				if e.is("oleObjects") {
					full = false
				}
			})
			return full
		}
		return true
	})
	return nil
}

// sizes writes out the widths and heights the other workbook's own font gives,
// where this one's is another, and that font for the cells there are none of.
func (b *bringing) sizes(x *node) {
	m := b.styles
	before := func(name string) int {
		order := []string{"sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols"}
		for i, k := range x.kids {
			if !slices.Contains(order[:slices.Index(order, name)], local(k.name)) {
				return i
			}
		}
		return len(x.kids)
	}
	f := x.kid("sheetFormatPr")
	if f == nil {
		f = el("sheetFormatPr", "defaultRowHeight", "15")
		x.kids = slices.Insert(x.kids, before("sheetFormatPr"), f)
	}
	num := func(v float64) string { return strconv.FormatFloat(v, 'f', -1, 64) }
	wide, _ := strconv.ParseFloat(f.get("defaultColWidth"), 64)
	if wide <= 0 {
		base := 8.0
		if v, err := strconv.ParseFloat(f.get("baseColWidth"), 64); err == nil {
			base = v
		}
		digit := 7.0
		if !m.sameFont() && !m.values {
			digit = max(m.src.digits, 1)
			if m.src.digits == 0 {
				digit = 7
			}
		}
		wide = math.Floor((base*digit+5+7)/8) * 8 / digit
	}
	if !m.values && !m.sameFont() {
		f.set("defaultColWidth", num(m.wide(wide)))
		f.set("customHeight", "1") // or Excel gives rows what its own font takes
		if (m.src.digits == 0 || m.dst.digits == 0) && x.kid("cols") != nil {
			b.said = append(b.said, fmt.Sprintf("its columns are as many digits wide as there, but the digits are %s's here, not %s's", m.dst.sight.Font, m.src.sight.Font))
		}
	}
	plain := m.cell(0)
	cols := x.kid("cols")
	if cols == nil && plain == 0 {
		return
	}
	if cols == nil {
		cols = el("cols")
		x.kids = slices.Insert(x.kids, before("cols"), cols)
	}
	var out []*node
	next := 1
	rest := func(to int) {
		if plain != 0 && next <= to {
			out = append(out, el("col", "min", strconv.Itoa(next), "max", strconv.Itoa(to), "width", num(m.wide(wide)), "style", strconv.Itoa(plain)))
		}
	}
	slices.SortStableFunc(cols.kids, func(p, q *node) int {
		i, _ := strconv.Atoi(p.get("min"))
		j, _ := strconv.Atoi(q.get("min"))
		return i - j
	})
	for _, c := range cols.kids {
		lo, err1 := strconv.Atoi(c.get("min"))
		hi, err2 := strconv.Atoi(c.get("max"))
		if err1 != nil || err2 != nil || lo < next || hi < lo {
			continue
		}
		rest(lo - 1)
		was, _ := strconv.Atoi(c.get("style"))
		if s := m.cell(was); s != 0 {
			c.set("style", strconv.Itoa(s))
		} else {
			c.drop("style")
		}
		if w, err := strconv.ParseFloat(c.get("width"), 64); err == nil {
			if now := m.wide(w); now != w {
				c.set("width", num(now))
			}
		} else {
			c.set("width", num(m.wide(wide)))
		}
		out = append(out, c)
		next = hi + 1
	}
	rest(grid.MaxCols)
	if cols.kids = out; len(out) == 0 {
		x.keep(func(k *node) bool { return k != cols })
	}
}

// rulePlace is where a rule is, for what is said of it.
func rulePlace(n *node) string {
	sq := n.get("sqref")
	if s := n.kid("sqref"); sq == "" && s != nil {
		sq = strings.TrimSpace(s.text)
	}
	first, _, more := strings.Cut(sq, " ")
	if more {
		first += " …"
	}
	return first
}

// formulaNodes are the elements of a rule that hold its formulas.
func formulaNodes(n *node) (out []*node) {
	n.each(func(k *node) {
		if len(k.kids) == 0 && slices.Contains([]string{"formula", "formula1", "formula2", "f"}, local(k.name)) && strings.TrimSpace(k.text) != "" {
			out = append(out, k)
		}
	})
	return out
}

// condFormats has the sheet's conditional formats read the copy. One that reads
// what does not come has the values it reads instead, or is left out.
func (b *bringing) condFormats(x *node) error {
	gone := map[string]bool{} // rules left out, by the id that ties their two halves
	rule := func(block, r *node) bool {
		var lacks, lost string
		each := func(f string, set func(string)) {
			what, ok := b.comes(f)
			if !ok {
				if now, does := b.valued(f); does {
					lacks, f = what, now
				} else {
					lost = what
				}
			}
			set(b.renamed(f))
		}
		for _, f := range formulaNodes(r) {
			each(f.text, func(now string) { f.text = now })
		}
		r.each(func(v *node) {
			if v.is("cfvo") && v.has("val") {
				if _, err := strconv.ParseFloat(v.get("val"), 64); err != nil {
					each(v.get("val"), func(now string) { v.set("val", now) })
				}
			}
		})
		switch {
		case lost != "":
			b.lose(lostCond, lost, rulePlace(block))
			r.each(func(k *node) {
				if k.is("id") {
					gone[strings.TrimSpace(k.text)] = true
				}
			})
			return false
		case lacks != "":
			b.lose(lostCondValue, lacks, rulePlace(block))
		}
		return true
	}
	blocks := func(up *node) {
		up.keep(func(c *node) bool {
			if !c.is("conditionalFormatting") {
				return true
			}
			c.drop("pivot") // the cells come as ordinary cells
			c.keep(func(r *node) bool {
				return !r.is("cfRule") || !gone[r.get("id")] && rule(c, r)
			})
			return c.kid("cfRule") != nil
		})
	}
	blocks(x)
	x.each(func(k *node) {
		if k.is("conditionalFormattings") {
			blocks(k)
		}
	})
	return nil
}

// validations does so for its validations: a list of cells that do not come is
// written out.
func (b *bringing) validations(x *node) error {
	x.each(func(l *node) {
		if !l.is("dataValidations") {
			return
		}
		l.keep(func(v *node) bool {
			var lacks, lost string
			for _, f := range formulaNodes(v) {
				what, ok := b.comes(f.text)
				if !ok {
					now, does := "", false
					if v.get("type") == "list" {
						if now, does = b.listed(f.text); !does {
							if now = b.spread(f.text); now != f.text {
								_, does = b.comes(now)
							}
						}
					} else {
						now, does = b.valued(f.text)
					}
					if !does {
						lost = what
						continue
					}
					lacks, f.text = what, now
				}
				f.text = b.renamed(f.text)
			}
			switch {
			case lost != "":
				b.lose(lostValid, lost, rulePlace(v))
				return false
			case lacks != "":
				b.lose(lostValidValue, lacks, rulePlace(v))
			}
			return true
		})
		if l.has("count") {
			l.set("count", strconv.Itoa(len(l.kids)))
		}
	})
	return nil
}

func (b *bringing) sparklines(x *node) {
	x.each(func(l *node) {
		if !l.is("sparklineGroups") {
			return
		}
		l.keep(func(g *node) bool {
			g.keep(func(f *node) bool {
				if !f.is("f") {
					return true
				}
				if what, ok := b.comes(f.text); !ok {
					b.said = append(b.said, "sparklines are spaced evenly here: their dates are in "+what+", which did not come")
					g.drop("dateAxis")
					return false
				}
				f.text = b.renamed(f.text)
				return true
			})
			s := g.kid("sparklines")
			if s == nil {
				return false
			}
			s.keep(func(one *node) bool {
				f := one.kid("f")
				if f == nil {
					return true
				}
				if what, ok := b.comes(f.text); !ok {
					b.lose(lostSpark, what, rulePlace(one))
					return false
				}
				f.text = b.renamed(f.text)
				return true
			})
			return len(s.kids) > 0
		})
	})
}

// links has links within the workbook lead to the copy, and takes off those to
// what did not come.
func (b *bringing) links(x *node, gone map[string]bool) {
	l := x.kid("hyperlinks")
	if l == nil {
		return
	}
	l.keep(func(h *node) bool {
		to := h.get("location")
		if to == "" || h.get("r:id") != "" && !gone[h.get("r:id")] {
			return true // to an address outside, and a place there
		}
		what, ok := b.linkTo(to)
		if !ok {
			b.lose(lostLink, what, h.get("ref"))
			return false
		}
		h.set("location", b.renamed(to))
		return true
	})
}

func (b *bringing) linkTo(to string) (what string, ok bool) {
	return b.comes(strings.TrimPrefix(to, "#"))
}

// aDay tells whether a number may be a day of our time.
func aDay(n float64) bool { return n > 10000 && n < 80000 }

// daysOn tells whether the numbers in an area are days, and whether some are not.
func (b *bringing) daysOn(area string) (days, others bool) {
	for _, part := range strings.Fields(area) {
		r, err := grid.ParseRange(part)
		if err != nil {
			continue
		}
		b.sheet.Each(r.Intersect(b.sheet.Used()), func(row, col int, c *grid.Cell) {
			switch v := b.from.Value(b.sheet, row, col); {
			case b.dated(c):
				days = true
			case v != nil && v.Kind == grid.Number, c.Fmt != 0:
				others = true
			}
		})
	}
	return days, others
}

// hasDay tells whether a formula, or a name it uses, has a number written in it
// that may be a day.
func (b *bringing) hasDay(f string, seen map[*broughtName]bool) bool {
	if slices.ContainsFunc(formula.Numbers(f), aDay) {
		return true
	}
	for _, w := range b.words(f, formula.DepsOf(f)) {
		if n := b.name(w); n != nil && !seen[n] {
			seen[n] = true
			if b.hasDay(n.text, seen) {
				return true
			}
		}
	}
	return false
}

// ruleArea is where a rule is, all of it.
func ruleArea(n *node) string {
	if s := n.kid("sqref"); s != nil && n.get("sqref") == "" {
		return s.text
	}
	return n.get("sqref")
}

// outsideDates moves the days written in rules, where the workbooks count from
// different years. A number by itself is a day where the rule's cells are days; in a
// longer formula nobody can tell, and the sheet is refused.
func (b *bringing) outsideDates(x *node) error {
	if b.days == 0 {
		return nil
	}
	var bad string
	// moved is a rule's formula or number as it is here.
	moved := func(f string, days, others bool, of string) string {
		n, err := strconv.ParseFloat(strings.TrimPrefix(strings.TrimSpace(f), "="), 64)
		switch {
		case err != nil:
			if b.hasDay(f, map[*broughtName]bool{}) {
				bad = of
			}
		case n == 0: // no day, but none at all
		case days && !others:
			return strconv.FormatFloat(n+b.days, 'f', -1, 64)
		case days == others && aDay(n):
			bad = of
		}
		return f
	}
	x.each(func(k *node) {
		switch {
		case k.is("dataValidation"):
			days, others := b.daysOn(ruleArea(k))
			switch k.get("type") {
			case "date":
				days, others = true, false
			case "custom", "whole", "decimal":
			default:
				return
			}
			for _, f := range formulaNodes(k) {
				f.text = moved(f.text, days, others, "the validation on "+rulePlace(k))
			}
		case k.is("conditionalFormatting"):
			days, others := b.daysOn(ruleArea(k))
			of := "the conditional format on " + rulePlace(k)
			points := map[*node]bool{} // of a scale, bars or icons: a number among percentages
			k.each(func(p *node) {
				if !p.is("cfvo") {
					return
				}
				for _, f := range formulaNodes(p) {
					points[f] = true
				}
				if t := p.get("type"); t != "num" && t != "formula" {
					return
				}
				if p.has("val") {
					p.set("val", moved(p.get("val"), days, others, of))
				}
				for _, f := range formulaNodes(p) {
					f.text = moved(f.text, days, others, of)
				}
			})
			for _, f := range formulaNodes(k) {
				if !points[f] {
					f.text = moved(f.text, days, others, of)
				}
			}
		case k.is("inputCells"): // of a scenario
			days, others := b.daysOn(k.get("r"))
			if n, err := strconv.ParseFloat(k.get("val"), 64); err == nil && n != 0 {
				k.set("val", moved(k.get("val"), days, others, "a scenario"))
			}
		case k.is("customFilter"), k.is("dynamicFilter"):
			if n, err := strconv.ParseFloat(k.get("val"), 64); err == nil && aDay(n) {
				bad = "its filter"
			}
		}
	})
	if bad != "" {
		return fmt.Errorf("the two workbooks count days from different years (1900 and 1904), and %s may have a day written as a number", bad)
	}
	return nil
}

func cmpOr(a, b string) string {
	if a != "" {
		return a
	}
	return b
}

// related brings the parts a sheet is related to, and gives the ids of those
// that do not come.
func (b *bringing) related(rels *[]*node, part, to string, links *node) (gone map[string]bool, err error) {
	gone = map[string]bool{}
	list, err := b.src.p.rels(relsOf(part), path.Dir(part))
	if err != nil {
		return gone, nil // none
	}
	lost := map[string]int{}
	for _, r := range list {
		kind := relKind(r)
		if r.TargetMode == "External" {
			if kind != "/hyperlink" && kind != "/image" {
				gone[r.ID] = true
				continue
			}
			if place, inside := strings.CutPrefix(r.Target, "#"); inside {
				if what, ok := b.linkTo(place); !ok {
					if links != nil {
						for _, h := range links.kids {
							if h.get("id") == r.ID {
								b.lose(lostLink, what, h.get("ref"))
							}
						}
					} else {
						b.lose(lostLink, what, part)
					}
					gone[r.ID] = true
					continue
				}
				r.Target = "#" + b.renamed(place)
			}
			*rels = append(*rels, el("Relationship", "Id", r.ID, "Type", r.Type, "Target", r.Target, "TargetMode", "External"))
			continue
		}
		if !slices.Contains(relKeeps, kind) || !b.src.has(r.Target) {
			gone[r.ID] = true
			if what := relSaid[kind]; what != "" {
				lost[what]++
			} else if kind != "/pivotTable" { // said of the sheet
				lost[unknownPart]++
			}
			continue
		}
		now, err := b.bringPart(r.Target, kind)
		if err != nil {
			return nil, err
		}
		if now == "" {
			gone[r.ID] = true
			continue
		}
		*rels = append(*rels, el("Relationship", "Id", r.ID, "Type", r.Type, "Target", relativeTo(to, now)))
	}
	for _, what := range []string{"embedded object", "ActiveX control", "slicer", "timeline", unknownPart} {
		if n := lost[what]; n > 0 {
			one, more := "sheets cannot carry it", "sheets cannot carry them"
			if what == unknownPart {
				one, more = "sheets does not know what it is", "sheets does not know what they are"
			}
			b.leave(n, what, one, more)
		}
	}
	return gone, nil
}

// bringPart brings a part, with those it is related to, and gives its name here;
// "" where it does not come.
func (b *bringing) bringPart(part, kind string) (string, error) {
	if to, ok := b.copied[part]; ok {
		return to, nil
	}
	data, err := b.src.p.read(part)
	if err != nil {
		return "", err
	}
	if kind == "/image" || kind == "/hdphoto" || kind == "/svg" {
		for _, zp := range b.dst.list {
			if len(zp.data) == len(data) && bytes.Equal(zp.data, data) && strings.EqualFold(path.Ext(zp.name), path.Ext(part)) {
				b.copied[part] = zp.name
				return zp.name, nil
			}
		}
	}
	if kind == "/chartEx" {
		if what := b.newChartReads(data); what != "" {
			b.leave(1, "chart", "it reads "+what+", and is of a kind that cannot keep values of its own", "")
			return "", nil
		}
	}
	to := b.dst.free(part)
	b.copied[part] = to
	b.dst.put(to, data) // its name is taken
	var rels []*node
	gone, err := b.related(&rels, part, to, nil)
	if err != nil {
		return "", err
	}
	if data, err = b.partHere(part, kind, data, gone, &rels); err != nil {
		return "", err
	}
	b.dst.put(to, data)
	b.dst.putRels(to, rels)
	ct, byEnd := b.src.typeOf(strings.TrimPrefix(part, "/"))
	here, hereByEnd := b.dst.typeOf(to)
	switch {
	case ct == "" || hereByEnd && strings.EqualFold(ct, here):
	case byEnd && here == "":
		b.dst.typedEnd(path.Ext(to), ct)
	default:
		b.dst.typed(to, ct)
	}
	return to, nil
}

// typedEnd gives an extension its content type.
func (b *bookParts) typedEnd(ext, ct string) {
	raw, err := b.p.read("[Content_Types].xml")
	if err != nil {
		return
	}
	i := bytes.Index(raw, []byte("<Types"))
	if i < 0 {
		return
	}
	i += bytes.IndexByte(raw[i:], '>') + 1
	d := el("Default", "Extension", strings.TrimPrefix(ext, "."), "ContentType", ct).String()
	b.put("[Content_Types].xml", slices.Concat(raw[:i], []byte(d), raw[i:]))
}

var guid = regexp.MustCompile(`\{[0-9A-Fa-f]{8}-(?:[0-9A-Fa-f]{4}-){3}[0-9A-Fa-f]{12}\}`)

// partHere is a part as the copy has it.
func (b *bringing) partHere(part, kind string, data []byte, gone map[string]bool, rels *[]*node) ([]byte, error) {
	switch kind {
	case "/table":
		return b.tableHere(part, data)
	case "/drawing", "/chartUserShapes":
		return b.drawingHere(data, gone)
	case "/chart", "/chartEx":
		return b.chartHere(data, part, rels)
	case "/vmlDrawing":
		return controlVML.ReplaceAllFunc(data, func(m []byte) []byte {
			if bytes.HasPrefix(m, []byte("<x:FmlaMacro")) {
				b.macros = b.macros || !bytes.HasPrefix(m, []byte("<x:FmlaMacro><"))
				return []byte("<x:FmlaMacro></x:FmlaMacro>")
			}
			return rewriteGroup(controlVML, m, b.controlHere)
		}), nil
	case "/ctrlProp":
		return controlAttr.ReplaceAllFunc(data, func(m []byte) []byte { return rewriteGroup(controlAttr, m, b.controlHere) }), nil
	case "/comments", "/threadedComment":
		return b.threadsHere(kind, data)
	}
	return data, nil
}

// controlHere is what a control is linked to; "" for what does not come.
func (b *bringing) controlHere(f string) string {
	if strings.TrimSpace(f) == "" {
		return f
	}
	if what, ok := b.comes(f); !ok {
		b.lose(lostControl, what, f)
		return ""
	}
	return b.renamed(f)
}

// threadsHere gives comment threads marks of their own where this workbook has
// the same, and brings who wrote them.
func (b *bringing) threadsHere(kind string, data []byte) ([]byte, error) {
	if kind == "/threadedComment" {
		if err := b.people(data); err != nil {
			return nil, err
		}
	}
	n, err := readNode(data)
	if err != nil {
		return nil, err
	}
	b.styles.colors(n)
	again := func(id string) string {
		if to, ok := b.fresh[id]; ok {
			return to
		}
		taken := false
		for name, i := range b.dst.at {
			if (strings.Contains(name, "comment")) && !slices.Contains(b.broughtParts(), name) && bytes.Contains(b.dst.list[i].data, []byte(id)) {
				taken = true
			}
		}
		to := id
		if taken {
			h := sha256.Sum256([]byte(id + b.to))
			to = fmt.Sprintf("{%X-%X-%X-%X-%X}", h[:4], h[4:6], h[6:8], h[8:10], h[10:16])
		}
		b.fresh[id] = to
		return to
	}
	n.each(func(k *node) {
		switch {
		case k.is("threadedComment"):
			for _, a := range []string{"id", "parentId"} {
				if v := k.get(a); v != "" {
					k.set(a, again(v))
				}
			}
		case k.is("author"):
			k.text = guid.ReplaceAllStringFunc(k.text, again)
		case k.is("comment"):
			k.drop("xr:uid")
		}
	})
	return n.part(), nil
}

func (b *bringing) broughtParts() (out []string) {
	for _, to := range b.copied {
		out = append(out, strings.ToLower(to))
	}
	return out
}

// people brings who wrote the threads of a part.
func (b *bringing) people(threads []byte) error {
	from := b.src.rel("/person")
	if from == "" {
		return nil
	}
	raw, err := b.src.p.read(from)
	if err != nil {
		return err
	}
	theirs, err := readNode(raw)
	if err != nil {
		return err
	}
	to := b.dst.rel("/person")
	ours := &node{name: theirs.name, attrs: theirs.attrs}
	if to != "" {
		if raw, err = b.dst.p.read(to); err != nil {
			return err
		}
		if ours, err = readNode(raw); err != nil {
			return err
		}
	} else {
		to = path.Join(path.Dir(b.dst.wbPath), "persons/person.xml")
		b.dst.typed(to, "application/vnd.ms-excel.person+xml")
		b.dst.addRel(b.dst.wbPath, "http://schemas.microsoft.com/office/2017/10/relationships/person", relativeTo(b.dst.wbPath, to))
	}
	for _, p := range theirs.kids {
		id := p.get("id")
		if bytes.Contains(threads, []byte(id)) && !slices.ContainsFunc(ours.kids, func(o *node) bool { return o.get("id") == id }) {
			ours.kids = append(ours.kids, p)
		}
	}
	b.dst.put(to, ours.part())
	return nil
}

// tableHere is an Excel table's part.
func (b *bringing) tableHere(part string, data []byte) ([]byte, error) {
	var t *broughtTable
	for _, x := range b.tables {
		if strings.EqualFold(x.part, part) {
			t = x
		}
	}
	n, err := readNode(revisionID.ReplaceAll(data, nil))
	if err != nil || t == nil {
		return nil, fmt.Errorf("one of its Excel tables cannot be read")
	}
	most := 0
	for name, i := range b.dst.at {
		if strings.HasPrefix(name, "xl/tables/") && !strings.EqualFold(name, b.copied[part]) {
			most = max(most, tableNumber(b.dst.list[i].data))
		}
	}
	n.set("id", strconv.Itoa(most+1))
	n.set("name", t.to)
	n.set("displayName", t.to)
	b.styles.colors(n)
	n.each(func(k *node) {
		for i, a := range k.attrs {
			switch {
			case strings.HasSuffix(a.name, "DxfId") || a.name == "dxfId":
				if v, err := strconv.Atoi(a.value); err == nil {
					k.attrs[i].value = strconv.Itoa(b.styles.dxf(v))
				}
			}
		}
		for _, a := range []string{"headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"} {
			if k.has(a) && !b.styles.hasStyle(k.get(a)) {
				k.drop(a)
			}
		}
		if k.is("tableColumn") {
			k.keep(func(f *node) bool {
				if !f.is("calculatedColumnFormula") && !f.is("totalsRowFormula") {
					return true
				}
				if what, ok := b.comes(f.text); !ok {
					if f.is("totalsRowFormula") {
						k.drop("totalsRowFunction")
					} else {
						b.lose(lostTableFormula, what, t.name+"["+grid.UnescapedText(k.get("name"))+"]")
					}
					return false
				}
				f.text = b.renamed(f.text)
				return true
			})
		}
	})
	if s := n.kid("tableStyleInfo"); s != nil {
		if t.plain {
			s.drop("name")
		} else if s.has("name") {
			s.set("name", b.styles.tableStyle(s.get("name")))
		}
	}
	return n.part(), nil
}
