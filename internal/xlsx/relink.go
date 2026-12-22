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

// What reads cells from outside them goes along when a table's own acts (a
// total row, a header put in, another range) or a sheet's copy move them:
// sparklines, the shapes and form controls that show a cell, and what is
// drawn below the table. What desktop Excel does is recorded in
// internal/cli/testdata/excel-edits (linked-*).

var (
	sparkGroupEl  = regexp.MustCompile(`(?s)<x14:sparklineGroup\b[^>]*>.*?</x14:sparklineGroup>`)
	sparkGroupsEl = regexp.MustCompile(`(?s)<x14:sparklineGroups\b[^>]*>\s*</x14:sparklineGroups>`)
	emptyExt      = regexp.MustCompile(`(?s)<ext\b[^>]*>\s*</ext>`)
	lostSpark     = regexp.MustCompile(`<xm:f>[^<]*#REF![^<]*</xm:f>`)
	drawnEl       = regexp.MustCompile(`(?s)<((?:\w+:)?)(?:two|one)CellAnchor\b.*?</(?:\w+:)?(?:two|one)CellAnchor>`)
	drawnAs       = regexp.MustCompile(`^<[^>]*\seditAs="([^"]*)"`)
	drawnFrom     = regexp.MustCompile(`(?s)<(?:\w+:)?from>.*?</(?:\w+:)?from>`)
	drawnTo       = regexp.MustCompile(`(?s)<(?:\w+:)?to>.*?</(?:\w+:)?to>`)
	drawnRow      = regexp.MustCompile(`(<(?:\w+:)?row>)\s*(\d+)\s*(</)`)
	drawnCol      = regexp.MustCompile(`(<(?:\w+:)?col>)\s*(\d+)\s*(</)`)
	drawnRowOff   = regexp.MustCompile(`(<(?:\w+:)?rowOff>)\s*(-?\d+)\s*(</)`)
	drawnColOff   = regexp.MustCompile(`(<(?:\w+:)?colOff>)\s*(-?\d+)\s*(</)`)
)

// relink rewrites what every sheet's sparklines draw and shapes show, and
// moves the sparklines with their cells. refs rewrites a formula by the sheet
// it is on ("" where it always says one); cells says where a cell of a sheet
// went, false for one that is gone.
func (e *Editor) relink(refs func(f, home string) string, cells func(sheet string, row, col int) (int, int, bool)) error {
	for _, name := range e.f.GetSheetList() {
		if b, err := e.sheetPart(name); err != nil || !bytes.Contains(b, []byte("sparkline")) {
			continue
		}
		if err := e.relinkSparklines(name, refs, cells); err != nil {
			return err
		}
	}
	var parts []string
	e.f.Pkg.Range(func(k, _ any) bool {
		parts = append(parts, k.(string))
		return true
	})
	for _, part := range parts {
		e.rewriteDrawn(part, func(b []byte) []byte { return relinkShapes(part, b, func(f string) string { return refs(f, "") }) })
	}
	return nil
}

// relinkSparklines is relink for the sparklines of one sheet.
func (e *Editor) relinkSparklines(sheet string, refs func(f, home string) string, cells func(sheet string, row, col int) (int, int, bool)) error {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	list := ws.FieldByName("ExtLst")
	if !list.IsValid() || list.IsNil() {
		return nil
	}
	ext := list.Elem().FieldByName("Ext")
	was := ext.String()
	text := sparkGroupEl.ReplaceAllFunc([]byte(was), func(group []byte) []byte {
		left := 0
		group = sparklineEl.ReplaceAllFunc(group, func(el []byte) []byte {
			gone := false
			el = withSqref(el, func(sq string) string {
				row, col, ok := grid.ParseCell(sq)
				if !ok {
					return sq
				}
				if row, col, ok = cells(sheet, row, col); !ok {
					gone = true
					return sq
				}
				return grid.CellName(row, col)
			})
			if gone {
				return nil
			}
			left++
			return el
		})
		if left == 0 {
			return nil
		}
		group = xmF.ReplaceAllFunc(group, func(m []byte) []byte {
			return rewriteGroup(xmF, m, func(f string) string { return refs(f, sheet) })
		})
		return lostSpark.ReplaceAll(group, nil) // empty, as Excel leaves it
	})
	if string(text) == was {
		return nil
	}
	text = emptyExt.ReplaceAll(sparkGroupsEl.ReplaceAll(text, nil), nil)
	if len(bytes.TrimSpace(text)) == 0 {
		list.Set(reflect.Zero(list.Type()))
		return nil
	}
	ext.SetString(string(text))
	return nil
}

// relinkShapes rewrites the cells that the shapes and form controls of a part
// show; any other part stays as it is.
func relinkShapes(part string, b []byte, refs func(string) string) []byte {
	kind, re := elsewhere(part)
	if kind != "shape" && kind != "form control" {
		return b
	}
	return re.ReplaceAllFunc(b, func(m []byte) []byte {
		return rewriteGroup(re, m, func(f string) string {
			now := refs(f)
			if i := strings.LastIndex(f, "!"); i >= 0 && now == "#REF!" {
				return f[:i+1] + now // as Excel writes a cell that is gone
			}
			return now
		})
	})
}

// rewriteDrawn rewrites a drawing or a control's part.
func (e *Editor) rewriteDrawn(part string, fn func([]byte) []byte) {
	if kind, _ := elsewhere(part); kind != "shape" && kind != "form control" {
		return
	}
	if d, ok := e.f.Drawings.Load(part); ok && d != nil {
		b, err := xml.Marshal(d)
		if err != nil {
			return
		}
		e.f.Pkg.Store(part, append([]byte(xml.Header), b...))
		e.f.Drawings.Delete(part) // read again when it is next drawn on
	}
	if v, ok := e.f.Pkg.Load(part); ok {
		was, _ := v.([]byte)
		if now := fn(was); !bytes.Equal(now, was) {
			e.f.Pkg.Store(part, now)
		}
	}
}

// moveDrawnBand moves what is drawn on cells of a band that went down a row (n
// 1) or up (n -1). As in Excel, only what stands wholly in the band's columns
// goes along, or is stretched by its end, and not what is set to stay.
func (e *Editor) moveDrawnBand(b band, n int) {
	part := e.drawingOf(b.sheet)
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
		case n < 0 && row == b.at: // on the cells that went: to where they were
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
			if first < b.at && as == "oneCell" || n < 0 && first == b.at && last == b.at {
				return el
			}
			el = drawnFrom.ReplaceAllFunc(el, moved)
			return drawnTo.ReplaceAllFunc(el, moved)
		})
	})
}

// drawingOf is the part of a sheet's drawing, "" for none.
func (e *Editor) drawingOf(sheet string) string {
	of := func(dir string, rels []byte, id string) string {
		for _, el := range relEl.FindAll(rels, -1) {
			if t := tagText(el, " Target"); strings.HasSuffix(tagText(el, " Type"), "/drawing") && (id == "" || tagText(el, " Id") == id) {
				if strings.HasPrefix(t, "/") {
					return t[1:]
				}
				return path.Join(dir, t)
			}
		}
		return ""
	}
	if p, parts, err := openPkg(e.data); err == nil {
		if part := parts[e.savedName(sheet)]; part != "" {
			b, err := p.read(part)
			if err != nil {
				return ""
			}
			m := drawingEl.FindSubmatch(b)
			if m == nil {
				return ""
			}
			rels, err := p.read(path.Join(path.Dir(part), "_rels", path.Base(part)+".rels"))
			if err != nil {
				return ""
			}
			return of(path.Dir(part), rels, string(m[1]))
		}
	}
	// A sheet copied in this session.
	if v, ok := e.f.Pkg.Load(e.newSheetRels(sheet)); ok {
		b, _ := v.([]byte)
		return of("xl/worksheets", b, "")
	}
	return ""
}

// newSheetRels is the part of the relationships of a sheet made in this
// session.
func (e *Editor) newSheetRels(sheet string) string {
	for id, name := range e.f.GetSheetMap() {
		if name == sheet {
			return "xl/worksheets/_rels/sheet" + strconv.Itoa(id) + ".xml.rels"
		}
	}
	return ""
}

var (
	drawingEl  = regexp.MustCompile(`<drawing\b[^>]*\s\w+:id="([^"]*)"`)
	drawnLinks = regexp.MustCompile(`\sr:\w+="|<(?:\w+:)?(?:pic|graphicFrame|AlternateContent)\b`)
	drawnShape = regexp.MustCompile(`<(?:\w+:)?(?:sp|cxnSp|grpSp)\b`)
)

// copyShapes gives a sheet just copied the shapes drawn on the original, the
// cells they show its own, and says what it leaves out: what is drawn from a
// part of its own (a chart, a picture, a control).
func (e *Editor) copyShapes(from, to string) (left string, err error) {
	const charts = "charts and pictures are not copied"
	// The original's drawing is not the copy's.
	rels := e.newSheetRels(to)
	held, ok := e.f.Pkg.Load(rels)
	part := e.drawingOf(from)
	if !ok || part == "" {
		return charts, nil
	}
	e.rewriteDrawn(part, func(b []byte) []byte { return b })
	v, ok := e.f.Pkg.Load(part)
	if !ok {
		return charts, nil
	}
	n, shapes := 0, 0
	was := e.savedName(from)
	drawn := drawnEl.ReplaceAllFunc(v.([]byte), func(el []byte) []byte {
		if !drawnLinks.Match(el) {
			n++
			return el
		}
		if drawnShape.Match(el) {
			shapes++
		}
		left = charts
		return nil
	})
	if shapes > 0 {
		left = "charts, pictures, controls and shapes with a link or a picture are not copied"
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
		e.f.Pkg.Store(rels, list)
		return charts, nil
	}
	name := ""
	for k := 1; ; k++ {
		name = "xl/drawings/drawing" + strconv.Itoa(k) + ".xml"
		_, held := e.f.Pkg.Load(name)
		if _, open := e.f.Drawings.Load(name); !held && !open {
			break
		}
	}
	e.f.Pkg.Store(name, relinkShapes(name, drawn, func(f string) string { return formula.RenameSheet(f, was, to) }))
	e.f.Pkg.Store(rels, beforeEnd(list, "Relationships", `<Relationship Id="`+id+`" Type="`+docRelNS+`/drawing" Target="../drawings/`+path.Base(name)+`"/>`))
	for _, o := range e.f.ContentTypes.Overrides {
		if strings.EqualFold(o.PartName, "/"+part) {
			o.PartName = "/" + name
			e.f.ContentTypes.Overrides = append(e.f.ContentTypes.Overrides, o)
			break
		}
	}
	ws, err := e.worksheet(to)
	if err != nil {
		return "", err
	}
	f := ws.FieldByName("Drawing")
	d := reflect.New(f.Type().Elem())
	d.Elem().FieldByName("RID").SetString(id)
	f.Set(d)
	e.hasDrawings[to] = true
	return left, nil
}

// regrow rewrites what names (home ""), conditional formats and validations of
// every sheet say. In a rule over several cells, a reference that is not fixed
// is another for each of them, and stays.
func (e *Editor) regrow(refs func(f, home string) string) error {
	names := e.namesList()
	for i, n := range names {
		if text := refs(n.text, ""); text != n.text {
			names[i].text = text
			e.f.WorkBook.DefinedNames.DefinedName[n.at].Data = text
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
		args := condFormulas(rec.Args, over(rec.Range().String(), rec.Sheet))
		if words.Join(args) == words.Join(rec.Args) {
			continue
		}
		rec.Args = args
		if err := setAreas(e.f, rec, rec.Areas); err != nil {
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

// savedName is the name a sheet has in the workbook as it was opened, which
// the text of its parts goes by until it is saved.
func (e *Editor) savedName(sheet string) string {
	for i := len(e.patches.sheetEdits) - 1; i >= 0; i-- {
		if ed := e.patches.sheetEdits[i]; ed.to != "" && strings.EqualFold(ed.to, sheet) {
			sheet = ed.from
		}
	}
	return sheet
}

// ownLinks has what was copied with a sheet read the copy, as Excel's does.
func (e *Editor) ownLinks(from, to string) error {
	was := e.savedName(from)
	return e.relinkSparklines(to, func(f, _ string) string { return formula.RenameSheet(f, was, to) },
		func(_ string, row, col int) (int, int, bool) { return row, col, true })
}
