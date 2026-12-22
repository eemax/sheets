package xlsx

import (
	"encoding/xml"
	"fmt"
	"path"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// What an edit of rows, columns or cells cannot go through: pivot tables,
// whose cells are the pivot's own (Excel refuses too), and the parts sheets
// would have to rewrite as Excel does and cannot (a slicer's column, one
// filter of several).

// pivotAt is a pivot table where it stands.
type pivotAt struct {
	name, sheet string
	cells       grid.Range // its page fields above it too
}

func (p pivotAt) String() string {
	return fmt.Sprintf("the pivot table %s (%s)", p.name, grid.FormatRef(p.sheet, p.cells))
}

// pivotIn reads a pivot table's part, as w has moved it since.
func pivotIn(b []byte, sheet string, w *follower) (pivotAt, bool) {
	l := pivotLocation.Find(b)
	if l == nil {
		return pivotAt{}, false
	}
	a := attrsOf(string(l))
	r, err := grid.ParseRange(a["ref"])
	if err != nil {
		return pivotAt{}, false
	}
	if n, _ := strconv.Atoi(a["rowPageCount"]); n > 0 {
		r.R1 = max(1, r.R1-n-1) // and the empty row between
	}
	if w != nil && len(w.steps) > 0 {
		var ok bool
		if r, ok = w.place(r); !ok {
			return pivotAt{}, false
		}
	}
	return pivotAt{name: unescapeXML(attrsOf(string(wholeRoot.Find(b)))["name"]), sheet: sheet, cells: r}, true
}

// crosses tells whether rows (or columns, with cols) from..to put in before
// from, or deleted, go through cells.
func crosses(r grid.Range, cols bool, from, to int, insert bool) bool {
	lo, hi := r.R1, r.R2
	if cols {
		lo, hi = r.C1, r.C2
	}
	if insert {
		return from > lo && from <= hi
	}
	return from <= hi && to >= lo
}

// partRels are the relationships of a part, as excelize holds the package.
func (e *Editor) partRels(part string) []xRel {
	rels := path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
	var list []xRel
	if v, ok := e.f.Relationships.Load(rels); ok && !reflect.ValueOf(v).IsNil() {
		of := reflect.ValueOf(v).Elem().FieldByName("Relationships")
		for i := 0; i < of.Len(); i++ {
			r := of.Index(i)
			list = append(list, xRel{ID: r.FieldByName("ID").String(), Type: r.FieldByName("Type").String(), Target: r.FieldByName("Target").String()})
		}
	} else if b, ok := e.f.Pkg.Load(rels); ok {
		var x struct {
			Rels []xRel `xml:"Relationship"`
		}
		if xml.Unmarshal(b.([]byte), &x) == nil {
			list = x.Rels
		}
	}
	for i, r := range list {
		if strings.HasPrefix(r.Target, "/") {
			list[i].Target = r.Target[1:]
		} else {
			list[i].Target = path.Join(path.Dir(part), r.Target)
		}
	}
	return list
}

// pivotsOn are the pivot tables on a sheet, where they stand now.
func (e *Editor) pivotsOn(sheet string) []pivotAt {
	part, _, err := e.worksheetPart(sheet)
	if err != nil {
		return nil
	}
	var out []pivotAt
	for _, r := range e.partRels(part) {
		if !strings.HasSuffix(r.Type, "/pivotTable") {
			continue
		}
		if b, ok := e.f.Pkg.Load(r.Target); ok {
			if p, ok := pivotIn(b.([]byte), sheet, e.patches.follow[sheet]); ok {
				out = append(out, p)
			}
		}
	}
	return out
}

// checkLines refuses rows or columns from..to of a sheet that would go
// through a pivot table, or take one of several filters away.
func (e *Editor) checkLines(sheet string, cols bool, from, to int, insert bool) error {
	for _, p := range e.pivotsOn(sheet) {
		if crosses(p.cells, cols, from, to, insert) {
			what := "rows " + strconv.Itoa(from) + ":" + strconv.Itoa(to)
			if cols {
				what = "columns " + grid.ColName(from) + ":" + grid.ColName(to)
			}
			if insert {
				return fmt.Errorf("new %s would go through %s, which Excel does not let anyone change by hand; put them above, below or beside it", strings.Fields(what)[0], p)
			}
			return fmt.Errorf("%s hold part of %s, whose cells Excel does not let anyone delete by hand; change or delete the pivot table in Excel", what, p)
		}
	}
	for _, r := range e.whatIfOn(sheet) {
		if insert {
			if crosses(r, cols, from, to, true) {
				return partOfWhatIf("new rows or columns there would go through", sheet, r, "put them beside it")
			}
			continue
		}
		lines := grid.Range{R1: from, C1: 1, R2: to, C2: grid.MaxCols}
		if cols {
			lines = grid.Range{R1: 1, C1: from, R2: grid.MaxRows, C2: to}
		}
		if err := e.checkWhatIf(sheet, lines, "delete"); err != nil {
			return err
		}
	}
	if !cols || insert {
		return nil
	}
	// The one filter set goes with its column, and its rows show, as in
	// Excel; with others set, which rows show is Excel's to work out.
	ref, set := e.filterColumns(sheet)
	var in []int
	for _, c := range set {
		if c >= from && c <= to {
			in = append(in, c)
		}
	}
	if len(in) > 0 && len(in) < len(set) {
		return fmt.Errorf("%s is filtered by column %s and by others: with that column gone, which rows show is for Excel to work out; clear the filter first (sheets view %s --no-filter)",
			grid.FormatRef(sheet, ref), grid.ColName(in[0]), grid.QuoteSheet(sheet))
	}
	return nil
}

// filterColumns gives a sheet's filter, and the columns with one set.
func (e *Editor) filterColumns(sheet string) (grid.Range, []int) {
	_, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return grid.Range{}, nil
	}
	af := ws.FieldByName("AutoFilter")
	if af.IsNil() {
		return grid.Range{}, nil
	}
	r, err := grid.ParseRange(strings.ReplaceAll(af.Elem().FieldByName("Ref").String(), "$", ""))
	if err != nil {
		return grid.Range{}, nil
	}
	var out []int
	list := af.Elem().FieldByName("FilterColumn")
	for i := 0; i < list.Len(); i++ {
		out = append(out, r.C1+int(list.Index(i).Elem().FieldByName("ColID").Int()))
	}
	return r, out
}

// checkPivotCells refuses to move cells from src to dst through a pivot table,
// but for one moved whole.
func (e *Editor) checkPivotCells(from string, src grid.Range, to string, dst grid.Range) error {
	for _, x := range []struct {
		sheet string
		r     grid.Range
		whole bool
	}{{from, src, true}, {to, dst, false}} {
		for _, p := range e.pivotsOn(x.sheet) {
			if at := p.cells.Intersect(x.r); at.Empty() || x.whole && at == p.cells && strings.EqualFold(from, to) {
				continue
			}
			return fmt.Errorf("%s reaches into %s, whose cells Excel does not let anyone move or replace by hand; nothing was changed", grid.FormatRef(x.sheet, x.r), p)
		}
	}
	return nil
}

var (
	tableSlicer = regexp.MustCompile(`<(?:\w+:)?tableSlicerCache\b[^>]*>`)
	tableEl     = regexp.MustCompile(`<(?:\w+:)?table\b[^>]*>`)
)

// checkSlicers refuses to delete a table's columns from..to (0-based) when a
// slicer filters by one: Excel deletes the slicer with it.
func (e *Editor) checkSlicers(t tableNow, from, to int) error {
	id := attrsOf(string(tableEl.Find(t.xml)))["id"]
	cols := map[string]string{}
	for i, tag := range tableColumnTag.FindAll(t.xml, -1) {
		if i >= from && i <= to {
			a := attrsOf(string(tag))
			cols[a["id"]] = unescapeXML(a["name"])
		}
	}
	var err error
	e.f.Pkg.Range(func(k, v any) bool {
		if !strings.Contains(strings.ToLower(k.(string)), "slicercache") {
			return true
		}
		b := v.([]byte)
		for _, tag := range tableSlicer.FindAll(b, -1) {
			a := attrsOf(string(tag))
			if name, ok := cols[a["column"]]; ok && a["tableId"] == id {
				err = fmt.Errorf("a slicer (%s) filters Excel table %s by its column %q, and Excel would delete it with the column; delete the slicer in Excel first",
					unescapeXML(attrsOf(string(wholeRoot.Find(b)))["name"]), t, name)
				return false
			}
		}
		return true
	})
	return err
}

// whatIfOn are the cells the what-if data tables of a sheet fill: where they
// stand now, by where they were read.
func (e *Editor) whatIfOn(sheet string) map[grid.Range]grid.Range {
	w := e.patches.follow[sheet]
	if w == nil {
		return nil
	}
	s := e.wb.Sheet(sheet)
	if s == nil || len(s.WhatIf) == 0 {
		return nil
	}
	out := map[grid.Range]grid.Range{}
	for _, was := range s.WhatIf {
		if now, ok := w.place(was); ok && !slices.Contains(e.whatIfGone[w.home], was) {
			out[was] = now
		}
	}
	return out
}

// whatIfIn finds a what-if data table with cells in r.
func (e *Editor) whatIfIn(sheet string, r grid.Range) (grid.Range, bool) {
	for _, w := range e.whatIfOn(sheet) {
		if !w.Intersect(r).Empty() {
			return w, true
		}
	}
	return grid.Range{}, false
}

// checkWhatIf refuses an edit of part of a what-if data table, as Excel does.
func (e *Editor) checkWhatIf(sheet string, r grid.Range, verb string) error {
	for _, w := range e.whatIfOn(sheet) {
		if w.Intersect(r).Empty() || verb == "copy" { // a copy is of its values, as Excel's
			continue
		}
		if !within([]grid.Range{w}, r) {
			return partOfWhatIf(grid.FormatRef(sheet, r)+" takes in part of", sheet, w, verb+" all of "+w.String()+", or none of it")
		}
		if verb == "move" {
			return fmt.Errorf("%s holds %s, which sheets cannot move: move it in Excel", grid.FormatRef(sheet, r), whatIfNamed(sheet, w))
		}
	}
	return nil
}

// dropWhatIf forgets the what-if data tables a range takes in whole.
func (e *Editor) dropWhatIf(sheet string, r grid.Range) {
	for was, w := range e.whatIfOn(sheet) {
		if within([]grid.Range{w}, r) {
			if e.whatIfGone == nil {
				e.whatIfGone = map[string][]grid.Range{}
			}
			home := e.patches.follow[sheet].home
			e.whatIfGone[home] = append(e.whatIfGone[home], was)
		}
	}
}

func whatIfNamed(sheet string, r grid.Range) string {
	return "the what-if data table " + grid.FormatRef(sheet, r) + " (Data > What-If Analysis)"
}

func partOfWhatIf(what, sheet string, r grid.Range, instead string) error {
	return fmt.Errorf("%s %s, and Excel does not change part of one: %s", what, whatIfNamed(sheet, r), instead)
}
