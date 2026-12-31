package xlsx

import (
	"maps"
	"reflect"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
)

// The same reader that draws cells supplies the styles of missing cells,
// line sizes and things an edit may change without writing a cell.
func (l *Locks) read(p *pkg, part string, b, tail []byte) {
	s := Sight{palette: &sightPalette{}}
	v, err := s.sheet(readSight(b, true, 0, false, true))
	if err != nil {
		v = &readSheet{SheetSight: SheetSight{cells: &Styles{}}}
	}
	l.view = v
	parts := p.sheetParts(part)
	v.Links = linksOf(v.links, parts.links)
	v.Notes = p.notesOf(parts, nil)
	if parts.drawing != "" && !l.May("objects") {
		l.charts = p.charts(parts.drawing)
	}
	l.filters = map[string]string{}
	addFilter := func(name string, xml []byte) {
		if el := autoFilterTag.Find(xml); el != nil {
			var choices strings.Builder
			for _, col := range filterColumnEl.FindAll(el, -1) {
				if n, err := readNode(col); err == nil {
					choices.WriteString(n.String())
				}
			}
			l.filters[name] = choices.String()
		}
	}
	addFilter("", tail)
	for _, t := range parts.tables {
		v.table(t)
		addFilter(t.name, t.xml)
	}
}

// A row's style is not its height. A look can split a run of like lines
// without changing their sizes or hiding any of them.
type lockSizes struct {
	hiddenRows, hiddenCols []grid.Run
	heights                []RowSize
	widths                 []ColSize
}

func sizesOf(v *readSheet) (z lockSizes) {
	for _, r := range v.Rows {
		if r.Hidden {
			z.hiddenRows = grid.AddRun(z.hiddenRows, r.From, r.To)
		}
		if r.Height == 0 || r.Fitted {
			continue
		}
		r.Style, r.Hidden = 0, false
		if n := len(z.heights); n > 0 && z.heights[n-1].To == r.From-1 && z.heights[n-1].Height == r.Height {
			z.heights[n-1].To = r.To
		} else {
			z.heights = append(z.heights, r)
		}
	}
	for _, c := range v.Cols {
		if c.Hidden {
			z.hiddenCols = grid.AddRun(z.hiddenCols, c.From, c.To)
		}
		if c.Width == v.DefaultWidth {
			continue
		}
		c.Style, c.Hidden = 0, false
		if n := len(z.widths); n > 0 && z.widths[n-1].To == c.From-1 && z.widths[n-1].Width == c.Width {
			z.widths[n-1].To = c.To
		} else {
			z.widths = append(z.widths, c)
		}
	}
	return z
}

// LockEdit distinguishes direct changes from references following a
// structural edit. Given means a look, rule or note not already reported
// with the locked cells that received it.
type LockEdit struct {
	Lines, Sorted, Given bool
	Following            bool // references may have moved, here or on another sheet
}

// Refused compares things outside the cells. In particular, permission to
// use a filter is not permission to put its buttons on or take them off.
// Don't mistake a feature following its lines for a separate edit of it.
func (l *Locks) Refused(now *Locks, edit LockEdit) []string {
	a, b := l.view, now.view
	var out []string
	tables := !slices.EqualFunc(a.Tables, b.Tables, func(x, y grid.NamedTable) bool {
		return x.Name == y.Name && x.Style == y.Style && x.Totals == y.Totals && (edit.Lines || x.Range == y.Range)
	})
	if tables {
		out = append(out, "tables may not be changed")
	}
	filtering := !maps.Equal(l.filters, now.filters)
	buttons := !edit.Lines && a.Filter != b.Filter
	if filtering && !tables {
		buttons = buttons || !maps.EqualFunc(l.filters, now.filters, func(string, string) bool { return true })
	}
	switch {
	case buttons:
		out = append(out, "filter buttons may not be added, moved or removed")
	case filtering && !l.May("autoFilter") && !tables:
		out = append(out, "filtering is not allowed")
	}
	if !l.May("objects") && (len(l.charts) != len(now.charts) || !edit.Following && !reflect.DeepEqual(l.charts, now.charts)) {
		out = append(out, "charts may not be changed")
	}
	if edit.Lines || edit.Sorted {
		return out
	}
	from, to := sizesOf(a), sizesOf(b)
	group := !slices.Equal(a.Outline.Rows, b.Outline.Rows) || !slices.Equal(a.Outline.Cols, b.Outline.Cols) ||
		!filtering && !reflect.DeepEqual(a.Outline, b.Outline)
	if group {
		out = append(out, "groups may not be changed")
	}
	rows := !slices.Equal(from.hiddenRows, to.hiddenRows)
	if rows && !filtering && !group && (!l.May("formatRows") || !l.May("autoFilter")) && now.reapplied(from.hiddenRows) {
		if !l.May("autoFilter") {
			out = append(out, "filtering is not allowed")
		}
		filtering = true
	}
	if !l.May("formatRows") && (!slices.Equal(from.heights, to.heights) || rows && !group && !filtering) {
		out = append(out, "rows may not be formatted, hidden or shown")
	}
	if !l.May("formatColumns") && (!slices.Equal(from.widths, to.widths) || !group && !slices.Equal(from.hiddenCols, to.hiddenCols)) {
		out = append(out, "columns may not be formatted, hidden or shown")
	}
	if edit.Given {
		if !l.May("objects") && !slices.Equal(a.Notes, b.Notes) {
			out = append(out, "notes may not be changed")
		}
		if !l.May("insertHyperlinks") && !slices.Equal(a.Links, b.Links) {
			out = append(out, "hyperlinks may not be changed")
		}
		if !reflect.DeepEqual(a.Validations, b.Validations) {
			out = append(out, "validation rules may not be changed")
		}
		if !l.May("formatCells") && !reflect.DeepEqual(a.Conditionals, b.Conditionals) {
			out = append(out, "conditional formats may not be changed")
		}
		if !slices.Equal(a.Merges, b.Merges) {
			out = append(out, "cells may not be merged or unmerged")
		}
	}
	return out
}

// An unchanged filter can hide different rows after a reapply. Only when
// rows actually changed under a choice, see if they now meet that filter.
func (l *Locks) reapplied(was []grid.Run) bool {
	active := false
	for _, choice := range l.filters {
		active = active || choice != ""
	}
	if !active {
		return false
	}
	wb, err := ReadSheets(l.data, func(sheet string) bool { return strings.EqualFold(sheet, l.Sheet) })
	if err != nil {
		return false
	}
	sh := wb.Sheet(l.Sheet)
	if sh == nil {
		return false
	}
	previous := &grid.Sheet{HiddenRows: was}
	for _, on := range filter.InUse(wb, sh) {
		show, err := on.Judge(nil)
		if err != nil {
			continue
		}
		first := on.Rows().R1
		came, went := turned(previous, first, show)
		if len(came)+len(went) > 0 {
			came, went = turned(sh, first, show)
			if len(came)+len(went) == 0 {
				return true
			}
		}
	}
	return false
}
