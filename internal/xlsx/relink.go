package xlsx

import (
	"bytes"
	"encoding/xml"
	"path"
	"reflect"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
)

// What a table's own acts (a total row, a header put in, another range) and a
// sheet's copy do to what follow.go does not know of: what is drawn below the
// table, the shapes a copy takes along, and the rules that grow with a table.
// What desktop Excel does is recorded in internal/cli/testdata/excel-edits
// (linked-*).

var (
	drawnEl     = regexp.MustCompile(`(?s)<((?:\w+:)?)(?:two|one)CellAnchor\b.*?</(?:\w+:)?(?:two|one)CellAnchor>`)
	drawnAs     = regexp.MustCompile(`^<[^>]*\seditAs="([^"]*)"`)
	drawnFrom   = regexp.MustCompile(`(?s)<(?:\w+:)?from>.*?</(?:\w+:)?from>`)
	drawnTo     = regexp.MustCompile(`(?s)<(?:\w+:)?to>.*?</(?:\w+:)?to>`)
	drawnRow    = regexp.MustCompile(`(<(?:\w+:)?row>)\s*(\d+)\s*(</)`)
	drawnCol    = regexp.MustCompile(`(<(?:\w+:)?col>)\s*(\d+)\s*(</)`)
	drawnRowOff = regexp.MustCompile(`(<(?:\w+:)?rowOff>)\s*(-?\d+)\s*(</)`)
	drawnColOff = regexp.MustCompile(`(<(?:\w+:)?colOff>)\s*(-?\d+)\s*(</)`)
)

// rewriteDrawn rewrites a drawing or a control's part.
func (e *Editor) rewriteDrawn(part string, fn func([]byte) []byte) {
	if kind, _ := elsewhere(part); kind != "shape" && kind != "form control" {
		return
	}
	if d, ok := e.f.beside().Drawings.Load(part); ok && d != nil {
		b, err := xml.Marshal(d)
		if err != nil {
			return
		}
		e.f.beside().Pkg.Store(part, append([]byte(xml.Header), b...))
		e.f.beside().Drawings.Delete(part) // read again when it is next drawn on
	}
	if v, ok := e.f.beside().Pkg.Load(part); ok {
		was, _ := v.([]byte)
		if now := fn(was); !bytes.Equal(now, was) {
			e.f.beside().Pkg.Store(part, now)
		}
	}
}

// moveDrawnBand moves what is drawn on cells of a band that went down (n rows)
// or up (-n). As in Excel, only what stands wholly in the band's columns
// goes along, or is stretched by its end, and not what is set to stay.
func (e *Editor) moveDrawnBand(b band, n int) {
	part := e.drawingPart(b.sheet)
	if part == "" {
		return
	}
	num := func(re *regexp.Regexp, el []byte) int {
		if g := re.FindSubmatch(el); g != nil {
			v, _ := strconv.Atoi(string(g[2]))
			return v
		}
		return 0
	}
	// moved is a corner after it: rows count from 0 in a drawing.
	moved := func(el []byte) []byte {
		row := num(drawnRow, el) + 1
		switch {
		case row < b.at:
			return el
		case n < 0 && row < b.at-n: // on the cells that went: to where they were
			el = drawnRow.ReplaceAll(el, []byte("${1}"+strconv.Itoa(b.at-1)+"${3}"))
			return drawnRowOff.ReplaceAll(el, []byte("${1}0${3}"))
		}
		return drawnRow.ReplaceAll(el, []byte("${1}"+strconv.Itoa(row-1+n)+"${3}"))
	}
	e.rewriteDrawn(part, func(data []byte) []byte {
		return drawnEl.ReplaceAllFunc(data, func(el []byte) []byte {
			as := ""
			if g := drawnAs.FindSubmatch(el); g != nil {
				as = string(g[1])
			}
			from, to := drawnFrom.Find(el), drawnTo.Find(el)
			if as == "absolute" || from == nil {
				return el
			}
			end := num(drawnCol, to)
			if num(drawnColOff, to) > 0 {
				end++ // it reaches into that column
			}
			if num(drawnCol, from)+1 < b.c1 || to == nil || end > b.c2 {
				return el
			}
			first, last := num(drawnRow, from)+1, num(drawnRow, to)+1
			if first < b.at && as == "oneCell" || n < 0 && first >= b.at && last < b.at-n {
				return el
			}
			el = drawnFrom.ReplaceAllFunc(el, moved)
			return drawnTo.ReplaceAllFunc(el, moved)
		})
	})
}

var (
	drawnLinks = regexp.MustCompile(`\sr:\w+="|<(?:\w+:)?(?:pic|graphicFrame|AlternateContent)\b`)
	relID      = regexp.MustCompile(`\sr:\w+="`)
	drawnShape = regexp.MustCompile(`<(?:\w+:)?(?:sp|cxnSp|grpSp)\b`)
)

// copyShapes gives a sheet just copied the shapes and charts drawn on the
// original, the cells they show its own, and says what it leaves out: what is
// drawn from another part of its own (a picture, a control).
func (e *Editor) copyShapes(from, to string) (left string, err error) {
	const charts = "charts and pictures are not copied" // none of them could be
	own, ws, err := e.worksheetPart(to)
	if err != nil {
		return "", err
	}
	// The original's drawing is not the copy's.
	rels := path.Join(path.Dir(own), "_rels", path.Base(own)+".rels")
	held, ok := e.f.beside().Pkg.Load(rels)
	part := e.drawingPart(from)
	if !ok || part == "" {
		return charts, nil
	}
	e.rewriteDrawn(part, func(b []byte) []byte { return b })
	v, ok := e.f.beside().Pkg.Load(part)
	if !ok {
		return charts, nil
	}
	n, shapes, dirRels := 0, 0, ""
	drawn := drawnEl.ReplaceAllFunc(v.([]byte), func(el []byte) []byte {
		if !drawnLinks.Match(el) {
			n++
			return el
		}
		if rel := e.copyChart(part, el, from, to); rel != "" {
			n++
			dirRels += rel
			return el
		}
		if drawnShape.Match(el) {
			shapes++
		}
		left = "pictures, and charts drawn with other parts, are not copied"
		return nil
	})
	if shapes > 0 {
		left = "pictures, controls and shapes with a link or a picture are not copied"
	}
	id := ""
	list := relEl.ReplaceAllFunc(held.([]byte), func(el []byte) []byte {
		if !strings.HasSuffix(tagText(el, " Type"), "/drawing") {
			return el
		}
		id = tagText(el, " Id")
		return nil
	})
	if n == 0 || id == "" {
		e.f.beside().Pkg.Store(rels, list)
		return charts, nil
	}
	name := ""
	for k := 1; ; k++ {
		name = "xl/drawings/drawing" + strconv.Itoa(k) + ".xml"
		_, held := e.f.beside().Pkg.Load(name)
		if _, open := e.f.beside().Drawings.Load(name); !held && !open {
			break
		}
	}
	// The cells they show become its own as it is saved, with all else it says
	// (patches.follow).
	e.f.beside().Pkg.Store(name, drawn)
	if dirRels != "" {
		e.f.beside().Pkg.Store("xl/drawings/_rels/"+path.Base(name)+".rels", []byte(xml.Header+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`+dirRels+`</Relationships>`))
	}
	e.f.beside().Pkg.Store(rels, beforeEnd(list, "Relationships", `<Relationship Id="`+id+`" Type="`+docRelNS+`/drawing" Target="../drawings/`+path.Base(name)+`"/>`))
	e.sameType(name, part)
	f := ws.FieldByName("Drawing")
	d := reflect.New(f.Type().Elem())
	d.Elem().FieldByName("RID").SetString(id)
	f.Set(d)
	e.hasDrawings[to] = true
	return left, nil
}

// sameType gives a new part the content type of the one it is a copy of.
func (e *Editor) sameType(name, of string) {
	for _, o := range e.f.beside().ContentTypes.Overrides {
		if strings.EqualFold(o.PartName, "/"+of) {
			o.PartName = "/" + name
			e.f.beside().ContentTypes.Overrides = append(e.f.beside().ContentTypes.Overrides, o)
			return
		}
	}
}

// copyChart copies the chart a drawing's element shows, with the parts that
// hold its style, to a sheet copied from another, whose cells it then reads
// instead, as Excel's does. It gives the relationship of the copy, under the
// id the element has: "" for an element that shows something else, or more.
func (e *Editor) copyChart(drawing string, el []byte, from, to string) string {
	ids := chartID.FindAllSubmatch(el, -1)
	if len(ids) != 1 || len(relID.FindAll(el, -1)) != 1 || bytes.Contains(el, []byte("AlternateContent")) {
		return ""
	}
	load := func(name string) []byte {
		v, _ := e.f.beside().Pkg.Load(name)
		b, _ := v.([]byte)
		return b
	}
	relsOf := func(part string) string { return path.Join(path.Dir(part), "_rels", path.Base(part)+".rels") }
	resolve := func(from, target string) string {
		if strings.HasPrefix(target, "/") {
			return target[1:]
		}
		return path.Join(path.Dir(from), target)
	}
	find := func(rels []byte, want func(el []byte) bool) (hit []byte) {
		for _, r := range relEl.FindAll(rels, -1) {
			if want(r) {
				return r
			}
		}
		return nil
	}
	rel := find(e.drawingRels(drawing), func(r []byte) bool {
		return tagText(r, " Id") == string(ids[0][1]) && strings.HasSuffix(tagText(r, " Type"), "/chart")
	})
	if rel == nil {
		return ""
	}
	part := resolve(drawing, tagText(rel, " Target"))
	body := load(part)
	// A chart tied to a pivot table cannot be retargeted to a copy that
	// has only its stored figures. Leave it out with other dependent charts.
	if body == nil || pivotOf.Match(body) {
		return ""
	}
	free := func(stem string) string {
		for k := 1; ; k++ {
			if name := stem + strconv.Itoa(k) + ".xml"; load(name) == nil {
				return name
			}
		}
	}
	name := free("xl/charts/chart")
	if held := load(relsOf(part)); held != nil {
		own := find(held, func(r []byte) bool {
			t := tagText(r, " Type")
			return !strings.HasSuffix(t, "/chartStyle") && !strings.HasSuffix(t, "/chartColorStyle")
		})
		if own != nil {
			return ""
		}
		e.f.beside().Pkg.Store(relsOf(name), relEl.ReplaceAllFunc(held, func(r []byte) []byte {
			was, stem := resolve(part, tagText(r, " Target")), "xl/charts/style"
			if strings.HasSuffix(tagText(r, " Type"), "/chartColorStyle") {
				stem = "xl/charts/colors"
			}
			if load(was) == nil {
				return nil
			}
			now := free(stem)
			e.f.beside().Pkg.Store(now, bytes.Clone(load(was)))
			e.sameType(now, was)
			return []byte(`<Relationship Id="` + tagText(r, " Id") + `" Type="` + tagText(r, " Type") + `" Target="` + path.Base(now) + `"/>`)
		}))
	}
	since := e.patches.rangeRewrites[e.patches.chartFrom[part]:]
	e.f.beside().Pkg.Store(name, chartFormula.ReplaceAllFunc(freshCaches(bytes.Clone(body), since, nil), func(m []byte) []byte {
		return rewriteGroup(chartFormula, m, func(f string) string { return formula.RenameSheet(f, from, to) })
	}))
	e.patches.chartFrom[name] = len(e.patches.rangeRewrites)
	e.sameType(name, part)
	return `<Relationship Id="` + string(ids[0][1]) + `" Type="` + docRelNS + `/chart" Target="../charts/` + path.Base(name) + `"/>`
}

// drawingRels are a drawing's relationships as they are now: excelize holds
// those it has read apart from the package.
func (e *Editor) drawingRels(part string) []byte {
	name := path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
	if v, ok := e.f.beside().Relationships.Load(name); ok && v != nil {
		if b, err := xml.Marshal(v); err == nil {
			return b
		}
	}
	v, _ := e.f.beside().Pkg.Load(name)
	b, _ := v.([]byte)
	return b
}

// regrow rewrites what names (home ""), conditional formats and validations of
// every sheet say. In a rule over several cells, a reference that is not fixed
// is another for each of them, and stays.
func (e *Editor) regrow(refs func(f, home string) string) error {
	names := e.namesList()
	for i, n := range names {
		if text := refs(n.text, ""); text != n.text {
			names[i].text = text
			e.f.beside().WorkBook.DefinedNames.DefinedName[n.at].Data = text
			if _, err := e.recomputeUsers(names, n.name, n.sheet); err != nil {
				return err
			}
			defer e.namesChanged()
		}
	}
	over := func(sqref, home string) func(string) string {
		if _, _, one := grid.ParseCell(sqref); one {
			return func(f string) string { return refs(f, home) }
		}
		return func(f string) string { return formula.FixedRefs(f, home, refs) }
	}
	rule := func(home string) func([]byte) []byte {
		return func(el []byte) []byte {
			sqref := ""
			withSqref(el, func(sq string) string { sqref = sq; return sq })
			return ruleFormulas(el, over(sqref, home))
		}
	}
	for home, sec := range e.patches.conds {
		sec.each(rule(home))
	}
	for _, rec := range e.Records() {
		if rec.Kind != "cond" {
			continue
		}
		args := condFormulas(rec.Args, over(sqrefOfRanges(rec.Areas), rec.Sheet))
		if words.Join(args) == words.Join(rec.Args) {
			continue
		}
		rec.Args = args
		if err := e.setAreas(rec, rec.Areas); err != nil {
			return err
		}
	}
	for _, name := range e.f.GetSheetList() {
		dvs, err := e.validationsNow(name)
		if err != nil {
			continue // a chart sheet
		}
		changes := false
		for _, dv := range dvs {
			for _, f := range []string{dv.Formula1, dv.Formula2} {
				f = unescapeXML(f)
				changes = changes || over(dv.Sqref, name)(f) != f
			}
		}
		if !changes {
			continue
		}
		held, err := e.holdValidations(name)
		if err != nil {
			return err
		}
		for _, dv := range held {
			for _, f := range []*string{&dv.Formula1, &dv.Formula2} {
				if *f != "" {
					*f = escapeXML(over(dv.Sqref, name)(unescapeXML(*f)))
				}
			}
		}
		if err := held.putBack(e, name, stay(func(f string) string { return f })); err != nil {
			return err
		}
	}
	e.x14Rule(rule)
	return nil
}
