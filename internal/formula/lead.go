package formula

import "strings"

// A Spot is one end of a reference: a cell, a whole column (Row 0) or a whole
// row (Col 0).
type Spot struct{ Row, Col int }

// Lead puts every reference of a formula where to says it stands: from one end
// to the other, the same twice for a single cell. sheet is the one the reference
// names, "" for the formula's own. One of which to says that it is nowhere becomes
// #REF!.
func Lead(f string, to func(sheet string, from, till Spot) (Spot, Spot, bool)) string {
	ps := tokenize(f)
	spot := func(p part) Spot {
		switch p.kind {
		case colRef:
			return Spot{Col: p.col}
		case rowRef:
			return Spot{Row: p.row}
		}
		return Spot{p.row, p.col}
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
		a, b, ok := to(sheet, spot(ps[first]), spot(ps[last]))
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
