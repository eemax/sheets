package xlsx

import (
	"fmt"
	"maps"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"unicode/utf16"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A copy of an Excel table, with its sheet or as cells, is a table of its
// own, as in Excel, and what is copied with it names the copy.

// copyName is the name Excel gives a table's copy: the table's with a
// number, two more than the workbook has tables or the first free from there.
func (e *Editor) copyName(name string) string {
	n := len(e.allTables()) + 2
	if formula.CheckName(name+strconv.Itoa(n)) != nil {
		name += "_" // a table M would make M3, a cell
	}
	for ; ; n++ {
		// A name as long as Excel takes loses its end for the number.
		num := strconv.Itoa(n)
		base := []rune(name)
		for len(utf16.Encode(base))+len(num) > 255 {
			base = base[:len(base)-1]
		}
		if to := string(base) + num; e.checkTableName(to, -1) == nil {
			return to
		}
	}
}

// revisionID is the mark Excel keeps of each table and column, one of its own.
var revisionID = regexp.MustCompile(`\sxr\d*:uid="[^"]*"`)

// copyTable places a copy of a table n rows and m columns on from it, on a
// sheet; rewrite is what its formulas become, copied there.
func (e *Editor) copyTable(t tableNow, name, sheet string, n, m int, rewrite func(string) string) error {
	src := t.was
	if b, ok := tablePartNow(src, e.patches.rangeRewrites); ok {
		src.xml = b
	}
	cp := tableSource{sheet: sheet, tablePart: tablePart{headers: t.headers, totals: t.totals}}
	cp.xml = append([]byte{}, revisionID.ReplaceAll(src.xml, nil)...)
	id := 0
	for _, o := range e.patches.tables {
		id = max(id, tableNumber(o.xml))
	}
	cp.xml = tableRoot.ReplaceAllFunc(cp.xml, func(b []byte) []byte {
		return []byte(setAttr(setAttr(setAttr(string(b), "id", strconv.Itoa(id+1)), "name", name), "displayName", name))
	})
	cp.xml = tableFormula.ReplaceAllFunc(cp.xml, func(b []byte) []byte { return rewriteGroup(tableFormula, b, rewrite) })
	if n != 0 || m != 0 {
		// Cells copied, not rows: what its filter hid did not come hidden.
		cp.xml = sortStateEl.ReplaceAll(filterCol.ReplaceAll(cp.xml, nil), nil)
	}
	cp.setRef(grid.Range{R1: t.ref.R1 + n, C1: t.ref.C1 + m, R2: t.ref.R2 + n, C2: t.ref.C2 + m})
	return e.placeTable(sheet, cp.xml)
}

// copySheetTables gives a sheet just copied tables of its own, and rewrites
// its formulas for it: they name the copy where they named the sheet or a
// table on it. The formulas read what they read before, so results stand.
func (e *Editor) copySheetTables(from, to string) (notes []string, rewrite func(string) string, err error) {
	type pair struct {
		t  tableNow
		to string
	}
	var ps []pair
	rewrite = func(f string) string {
		f = formula.RenameSheet(f, from, to)
		for _, p := range ps {
			f = formula.RenameTable(f, p.t.name, p.to)
		}
		return f
	}
	for _, t := range e.tablesOn(from) {
		name := e.copyName(t.name)
		ps = append(ps, pair{t, name})
		if err := e.copyTable(t, name, to, 0, 0, func(f string) string { return f }); err != nil {
			return nil, nil, err
		}
		notes = append(notes, fmt.Sprintf("its Excel table %s is %s on %s", t.name, name, grid.QuoteSheet(to)))
	}
	for i := range e.patches.tables[len(e.patches.tables)-len(ps):] {
		t := &e.patches.tables[len(e.patches.tables)-len(ps)+i]
		t.xml = tableFormula.ReplaceAllFunc(t.xml, func(b []byte) []byte { return rewriteGroup(tableFormula, b, rewrite) })
	}
	ws, err := e.worksheet(to)
	if err != nil {
		return nil, nil, err
	}
	e.eachHeldFormula(ws, func(f reflect.Value) {
		if text := f.String(); text != "" {
			if now := rewrite(text); now != text {
				f.SetString(now)
			}
		}
	})
	if sec := e.patches.conds[to]; sec != nil {
		sec.formulas(rewrite)
	}
	if s := e.wb.Sheet(to); s != nil {
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if c.Formula != "" {
				c.Formula = rewrite(c.Formula)
			}
		})
	}
	for i := range e.lines {
		if l := &e.lines[i]; strings.EqualFold(l.sheet, to) {
			l.text = rewrite(l.text)
		}
	}
	e.edits++
	return notes, rewrite, nil
}

// copyNames gives a sheet just copied names of its own, as Excel does
// (excel-edits/sheet-copy-names*): the original's own, and those of the
// workbook that read the original, themselves or through another name. They
// read the copy. The names copied are returned, but for those of printing.
func (e *Editor) copyNames(from, to string, rewrite func(string) string) []string {
	list := slices.DeleteFunc(slices.Clone(e.namesList()), func(n nameNow) bool {
		return chartNameID.MatchString(n.name) // made for the copied chart as it is saved (settleCharts)
	})
	texts := map[int]string{} // by place in the list
	own := map[string]bool{}
	for i, n := range list {
		if strings.EqualFold(n.sheet, from) {
			texts[i], own[strings.ToLower(n.name)] = rewrite(n.text), true
		}
	}
	macro := func(n nameNow) bool {
		d := e.f.beside().WorkBook.DefinedNames.DefinedName[n.at]
		return d.Function || d.VbProcedure || d.Xlm
	}
	for i, n := range list {
		if n.sheet == "" && !own[strings.ToLower(n.name)] && !macro(n) {
			if now := rewrite(n.text); now != n.text {
				texts[i] = now
			}
		}
	}
	for more := true; more; {
		more = false
		for i, n := range list {
			if n.sheet != "" || own[strings.ToLower(n.name)] || macro(n) {
				continue
			}
			for k := range texts {
				if u := list[k]; k != i && u.sheet == "" {
					was, ok := texts[i]
					if !ok {
						was = n.text
					}
					if now := formula.RenameName(was, "", u.name, grid.QuoteSheet(to)+"!"+u.name, func(on string) bool { return on == "" }); now != was {
						texts[i], more = now, true
					}
				}
			}
		}
	}
	at, _ := e.f.GetSheetIndex(to)
	var named []string
	for _, i := range slices.Sorted(maps.Keys(texts)) {
		n := list[i]
		d := e.f.beside().WorkBook.DefinedNames.DefinedName[n.at]
		sheet := at
		d.LocalSheetID, d.Data = &sheet, formula.ToFile(texts[i])
		e.f.beside().WorkBook.DefinedNames.DefinedName = append(e.f.beside().WorkBook.DefinedNames.DefinedName, d)
		if !strings.HasPrefix(n.name, "_xlnm.") {
			named = append(named, n.name)
		}
	}
	if len(texts) > 0 {
		e.namesChanged()
	}
	return named
}

// copiedValidations has the validations of a sheet just copied read the copy
// where they read the original.
func (e *Editor) copiedValidations(sheet string, rewrite func(string) string) error {
	mine := func(f string) string { return formula.OwnSheet(rewrite(f), sheet) }
	e.x14Rule(func(home string) func([]byte) []byte {
		if !strings.EqualFold(home, sheet) {
			return nil
		}
		return func(el []byte) []byte { return ruleFormulas(el, rewrite) }
	})
	dvs, err := e.validationsNow(sheet)
	if err != nil {
		return err
	}
	changes := false
	for _, dv := range dvs {
		for _, f := range []string{dv.Formula1, dv.Formula2} {
			f = unescapeXML(f)
			changes = changes || mine(f) != f
		}
	}
	if !changes {
		return nil
	}
	held, err := e.holdValidations(sheet)
	if err != nil {
		return err
	}
	for _, dv := range held {
		c := *dv
		c.Formula1, c.Formula2 = escapeXML(mine(unescapeXML(dv.Formula1))), escapeXML(mine(unescapeXML(dv.Formula2)))
		if err := e.f.beside().AddDataValidation(sheet, &c); err != nil {
			return err
		}
	}
	return nil
}

// eachHeldFormula gives fn the text of each cell formula of a sheet as
// excelize holds it.
func (e *Editor) eachHeldFormula(ws reflect.Value, fn func(reflect.Value)) {
	rows := e.f.sheetData(ws).FieldByName("Row")
	for i := 0; i < rows.Len(); i++ {
		cells := rows.Index(i).FieldByName("C")
		for j := 0; j < cells.Len(); j++ {
			if f := cells.Index(j).FieldByName("F"); !f.IsNil() {
				fn(f.Elem().FieldByName("Content"))
			}
		}
	}
}
