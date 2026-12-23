package xlsx

import (
	"cmp"
	"fmt"
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// What a style command set may not be what is seen: where a conditional format
// holds, its look wins over a cell's own. Said nothing of, "styled D5:D100"
// passes for all of them being yellow.

// Styled is cells given a look.
type Styled struct {
	Sheet string
	Areas []grid.Range
	Look  Look
}

// Covered is what conditional formats show in the place of a look given.
type Covered struct {
	Styled
	Cells int // of the areas, a merged one counting once
	Shows []Shown
	Maybe []Shown // what cannot be told: What is why
	// Others are how many more rules are on the cells.
	Others int
	// Pivot: a PivotTable's own rule, which reaches past the cells, is among
	// those told of: cells cannot leave it.
	Pivot bool
}

// Shown is what N of the cells show, for the rules on the ranges On.
type Shown struct {
	N    int
	What string // "#F2F2F2", "text #9C0006 and bold"
	Of   string // what of a cell's own it is over: "fill", "text colour"
	On   []string
}

// StyledSince lists what sheets style recorded in a file that it had not
// recorded in the file before (nil: there was none), the first first.
func StyledSince(before, after []byte) []Styled {
	now, _, err := rawRecords(after)
	if err != nil {
		return nil
	}
	had := map[string]bool{}
	if was, _, err := rawRecords(before); err == nil {
		for _, r := range was {
			had[r.name+r.Text()] = true
		}
	}
	var out []Styled
	for _, r := range now {
		if r.Kind != "style" || had[r.name+r.Text()] {
			continue
		}
		if l, err := ParseLook(r.Args); err == nil && l.CellStyle() {
			out = append(out, Styled{r.Sheet, r.Areas, l})
		}
	}
	return out
}

// PaintedOver works out which of the looks given are not what the file shows.
// wb is its contents, nil to read them where they are needed. Where two are on
// the same cells the later one counts.
func PaintedOver(data []byte, wb *grid.Workbook, styled []Styled) ([]Covered, error) {
	if len(styled) == 0 {
		return nil, nil
	}
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	type sheetRules struct {
		rules  []Rule
		merges []grid.Range
	}
	read := map[string]*sheetRules{}
	var out []Covered
	for i, st := range styled {
		k := strings.ToLower(st.Sheet)
		on := read[k]
		if on == nil {
			on = &sheetRules{}
			read[k] = on
			if part, ok := sheetPartOf(parts, st.Sheet); ok {
				b, err := p.read(part)
				if err != nil {
					return nil, err
				}
				if on.rules, err = p.rulesIn(b); err != nil {
					return nil, err
				}
				if len(on.rules) > 0 {
					on.merges = (&sheetLines{tail: afterCells(b)}).merged()
				}
			}
		}
		want := wantsOf(&st.Look)
		minds := func(ru *Rule) bool { return slices.ContainsFunc(want, func(w want1) bool { return w.other(ru) }) }
		if !slices.ContainsFunc(on.rules, func(ru Rule) bool { return minds(&ru) && overlaps(ru.cells, st.Areas) }) {
			continue
		}
		if wb == nil {
			if wb, err = ReadBytes(data); err != nil {
				return nil, err
			}
		}
		s := wb.Sheet(st.Sheet)
		if s == nil {
			continue
		}
		areas := lessCells(clipped(st.Areas, s.Used()), laterOver(styled[i+1:], st, want))
		if c := coveredBy(wb, on.rules, on.merges, st, areas, want, minds); c != nil {
			out = append(out, *c)
		}
	}
	return out, nil
}

func clipped(rs []grid.Range, used grid.Range) []grid.Range {
	var out []grid.Range
	for _, r := range rs {
		out = append(out, clip(r, used))
	}
	return out
}

// laterOver are the cells a later look sets all of this one's again.
func laterOver(later []Styled, st Styled, want []want1) []grid.Range {
	var out []grid.Range
	for _, l := range later {
		if !strings.EqualFold(l.Sheet, st.Sheet) {
			continue
		}
		sets := map[string]bool{}
		for _, w := range wantsOf(&l.Look) {
			sets[w.name] = true
		}
		if !slices.ContainsFunc(want, func(w want1) bool { return !sets[w.name] }) {
			out = append(out, l.Areas...)
		}
	}
	return out
}

// want1 is one property a look sets.
type want1 struct {
	name  string
	prop  int
	other func(*Rule) bool // whether a rule sets it otherwise
	shows func(*CellPaint) string
}

// wantsOf are the properties a look asks for that a rule can paint over: those
// asked by name, not the text colour that comes with a fill.
func wantsOf(l *Look) []want1 {
	var out []want1
	if l.Fill != "" {
		differs := func(fill, pattern string) bool {
			return fill != "" && (!strings.EqualFold(fill, l.Fill) || pattern != "")
		}
		out = append(out, want1{"fill", PaintFill,
			func(r *Rule) bool { return len(r.Scale) > 0 || differs(r.Look.Fill, r.Look.Pattern) },
			func(c *CellPaint) string {
				switch {
				case !differs(c.Look.Fill, c.Look.Pattern):
					return ""
				case c.Look.Fill == "none":
					return "no fill"
				case c.Look.Pattern == "gradient":
					return "a gradient"
				case c.Look.Pattern != "":
					return "a pattern"
				}
				return "#" + c.Look.Fill
			}})
	}
	if l.Color != "" && slices.ContainsFunc(l.Words(), func(w string) bool { return strings.HasPrefix(strings.ToLower(w), "color=") }) {
		out = append(out, want1{"text colour", PaintColor,
			func(r *Rule) bool { return r.Look.Color != "" && !strings.EqualFold(r.Look.Color, l.Color) },
			func(c *CellPaint) string {
				if c.Look.Color == "" || strings.EqualFold(c.Look.Color, l.Color) {
					return ""
				}
				return "text #" + c.Look.Color
			}})
	}
	for _, f := range []struct {
		name string
		prop int
		want *bool
		of   func(*RuleLook) *bool
	}{
		{"bold", PaintBold, l.Bold, func(r *RuleLook) *bool { return r.Bold }},
		{"italic", PaintItalic, l.Italic, func(r *RuleLook) *bool { return r.Italic }},
		{"underline", PaintUnder, l.Underline, func(r *RuleLook) *bool { return r.Under }},
		{"strike", PaintStrike, l.Strike, func(r *RuleLook) *bool { return r.Strike }},
	} {
		if f.want == nil {
			continue
		}
		differs := func(r *RuleLook) bool { return f.of(r) != nil && *f.of(r) != *f.want }
		out = append(out, want1{f.name, f.prop, func(r *Rule) bool { return differs(&r.Look) }, func(c *CellPaint) string {
			if !differs(&c.Look) {
				return ""
			}
			if *f.want {
				return "no " + f.name
			}
			return f.name
		}})
	}
	if l.NumFmt != "" {
		out = append(out, want1{"number format", PaintFormat,
			func(r *Rule) bool { return r.Look.NumFmt != "" && r.Look.NumFmt != l.NumFmt },
			func(c *CellPaint) string {
				if c.Look.NumFmt == "" || c.Look.NumFmt == l.NumFmt {
					return ""
				}
				return "the format " + c.Look.NumFmt
			}})
	}
	lines := map[string]RuleLine{}
	for _, b := range l.Borders {
		for _, side := range b.sidesAt(edgeTop | edgeBottom | edgeLeft | edgeRight) {
			lines[side] = RuleLine{borderNames[b.Style], strings.ToUpper(b.Color)}
		}
	}
	for i, side := range []string{"left", "right", "top", "bottom"} {
		line, ok := lines[side]
		if !ok {
			continue
		}
		out = append(out, want1{side + " border", PaintLeft + i,
			func(r *Rule) bool { x, ok := r.Look.Borders[side]; return ok && x != line },
			func(c *CellPaint) string {
				if x, ok := c.Look.Borders[side]; ok && x != line {
					return fmt.Sprintf("a %s border #%s at the %s", x.Style, x.Color, side)
				}
				return ""
			}})
	}
	return out
}

// coveredBy works out what rules show on the areas in the place of what a look
// asked; nil for nothing.
func coveredBy(wb *grid.Workbook, rules []Rule, merges []grid.Range, st Styled, areas []grid.Range, want []want1, minds func(*Rule) bool) *Covered {
	out := &Covered{Styled: st}
	if len(areas) == 0 {
		return nil
	}
	all := areas[0]
	for _, a := range areas {
		all = all.Union(a)
	}
	p := Paint(wb, rules, st.Sheet, all)
	// Told apart by what is shown and the rules it comes from.
	key := func(c *CellPaint) string {
		var shows, ofs []string
		var by, maybe []int
		for _, w := range want {
			b := c.By[w.prop]
			for _, u := range c.Unknown {
				if (b < 0 || u < b) && (w.other(&p.Rules[u]) || b >= 0 && p.Rules[u].Stop) {
					maybe = append(maybe, u)
				}
			}
			if len(maybe) > 0 || b < 0 {
				continue
			}
			if x := w.shows(c); x != "" {
				if w.prop == PaintFill && len(p.Rules[b].Scale) > 0 {
					x = "a colour of its scale"
				}
				shows, ofs, by = append(shows, x), append(ofs, w.name), append(by, b)
			}
		}
		if len(maybe) > 0 {
			return "?\x00" + fmt.Sprint(uniq(maybe))
		}
		if len(shows) == 0 {
			return ""
		}
		of := ofs[0]
		if len(ofs) > 1 {
			of = "look"
		}
		return joined(shows) + "\x00" + fmt.Sprint(uniq(by)) + "\x00" + of
	}
	seen := map[string]*tally{}
	add := func(r grid.Range, times int) {
		out.Cells += times * r.Rows() * r.Cols()
		for k, t := range p.tally(r, minds, key) {
			if seen[k] == nil {
				seen[k] = &tally{}
			}
			seen[k].n += times * t.n
		}
	}
	for _, a := range areas {
		add(a, 1)
		// Of merged cells only the first shows.
		for _, m := range merges {
			if x := m.Intersect(a); !x.Empty() && x.Rows()*x.Cols() > 1 {
				add(x, -1)
				add(grid.Range{R1: x.R1, C1: x.C1, R2: x.R1, C2: x.C1}, 1)
			}
		}
	}
	told := map[int]bool{}
	for _, k := range slices.Sorted(maps.Keys(seen)) {
		n := seen[k].n
		if k == "" || n <= 0 {
			continue
		}
		f := strings.Split(k, "\x00")
		s := Shown{N: n, What: f[0]}
		var whys []string
		for _, w := range strings.Fields(strings.Trim(f[1], "[]")) {
			i := 0
			fmt.Sscan(w, &i)
			told[i] = true
			out.Pivot = out.Pivot || p.Rules[i].Pivot && len(lessCells(p.Rules[i].cells, st.Areas)) > 0
			if on := rangesText(p.Rules[i].cells); !slices.Contains(s.On, on) {
				s.On = append(s.On, on)
			}
			if why := p.Why(i); why != "" && !slices.Contains(whys, why) {
				whys = append(whys, why)
			}
		}
		if f[0] == "?" {
			s.What = strings.Join(whys, "; ")
			out.Maybe = append(out.Maybe, s)
			continue
		}
		s.Of = f[2]
		// The same look by other rules is one thing to see.
		if i := slices.IndexFunc(out.Shows, func(x Shown) bool { return x.What == s.What }); i >= 0 {
			x := &out.Shows[i]
			x.N += s.N
			for _, on := range s.On {
				if !slices.Contains(x.On, on) {
					x.On = append(x.On, on)
				}
			}
			continue
		}
		out.Shows = append(out.Shows, s)
	}
	if len(out.Shows)+len(out.Maybe) == 0 {
		return nil
	}
	for i, ru := range p.Rules {
		if !told[i] && overlaps(ru.cells, st.Areas) {
			out.Others++
		}
	}
	byCount := func(a, b Shown) int { return cmp.Compare(b.N, a.N) }
	slices.SortStableFunc(out.Shows, byCount)
	slices.SortStableFunc(out.Maybe, byCount)
	return out
}

func uniq(is []int) []int {
	is = slices.Clone(is)
	slices.Sort(is)
	return slices.Compact(is)
}

func joined(ws []string) string {
	if n := len(ws); n > 1 {
		return strings.Join(ws[:n-1], ", ") + " and " + ws[n-1]
	}
	return ws[0]
}

// rangesText names a rule's ranges, the first few of many.
func rangesText(rs []grid.Range) string {
	const most = 3
	var out []string
	for i, r := range rs {
		if i == most && len(rs) > most+1 {
			return strings.Join(out, ",") + fmt.Sprintf(" and %d more", len(rs)-most)
		}
		out = append(out, r.String())
	}
	return strings.Join(out, ",")
}
