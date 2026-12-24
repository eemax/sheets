package formula

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A Spot is one end of a reference: a cell, a whole column (Row 0) or a whole
// row (Col 0).
type Spot struct{ Row, Col int }

// An End is one end of a reference as a formula writes it: with a $ before its
// row or its column, or without.
type End struct {
	Spot
	RowFixed, ColFixed bool
}

// Lead puts every reference of a formula where to says it stands: from one end
// to the other, the same twice for a single cell. sheet is the one the reference
// names, "" for the formula's own. One of which to says that it is nowhere becomes
// #REF!.
func Lead(f string, to func(sheet string, from, till Spot) (Spot, Spot, bool)) string {
	return LeadEnds(f, func(sheet string, from, till End) (string, Spot, Spot, bool) {
		a, b, ok := to(sheet, from.Spot, till.Spot)
		return sheet, a, b, ok
	})
}

// LeadEnds is Lead for one that has to know which ends are fixed, and that may
// say a reference is on another sheet now.
func LeadEnds(f string, to func(sheet string, from, till End) (string, Spot, Spot, bool)) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	end := func(p part) End {
		e := End{Spot{p.row, p.col}, p.rowAbs, p.colAbs}
		switch p.kind {
		case colRef:
			e.Row, e.RowFixed = 0, false
		case rowRef:
			e.Col, e.ColFixed = 0, false
		}
		return e
	}
	for i := 0; i < len(ps); i++ {
		if !ps[i].isRef {
			continue
		}
		first, last := i, i
		if i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef {
			last = i + 2
		}
		if ps[i].qualified && external(ps, i) {
			i = last
			continue
		}
		sheet := ""
		if ps[i].qualified {
			sheet = ps[i].sheet
		}
		from, till := end(ps[first]), end(ps[last])
		on, a, b, ok := to(sheet, from, till)
		if !ok {
			ps[first].isRef, ps[first].text = false, "#REF!"
			for j := first + 1; j <= last; j++ {
				ps[j].isRef, ps[j].text = false, ""
			}
			i = last
			continue
		}
		for _, x := range []struct {
			at int
			Spot
		}{{first, a}, {last, b}} {
			p := &ps[x.at]
			if p.kind != colRef {
				p.row = x.Row
			}
			if p.kind != rowRef {
				p.col = x.Col
			}
		}
		if last > first { // Excel writes the upper left end first
			p, q := &ps[first], &ps[last]
			if p.kind != colRef && p.row > q.row && from.Row <= till.Row {
				p.row, q.row, p.rowAbs, q.rowAbs = q.row, p.row, q.rowAbs, p.rowAbs
			}
			if p.kind != rowRef && p.col > q.col && from.Col <= till.Col {
				p.col, q.col, p.colAbs, q.colAbs = q.col, p.col, q.colAbs, p.colAbs
			}
		}
		if on != sheet {
			name := grid.QuoteSheet(on) + "!"
			if sheet == "" {
				ps[first].text, ps[first].isRef = name+ps[first].render(), false
			} else {
				lit := &ps[first-1]
				lit.text = strings.TrimSuffix(lit.text, qualifierOf(lit.text)) + name
			}
		}
		i = last
	}
	var b strings.Builder
	for _, p := range ps {
		if p.isRef {
			b.WriteString(p.render())
		} else {
			b.WriteString(p.text)
		}
	}
	return b.String()
}
