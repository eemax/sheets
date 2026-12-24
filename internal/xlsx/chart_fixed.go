package xlsx

import (
	"math"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

var heldValues = regexp.MustCompile(`Lit>|tx>\s*<(?:[\w.-]+:)?v>`)

// fixed reads what a chart draws from values of its own, not from cells.
func (p *pkg) fixed(part string, c *grid.Chart) {
	b, err := p.read(part)
	if err != nil || !heldValues.Match(b) {
		return
	}
	n, err := readNode(b)
	if err != nil {
		return
	}
	at := 0
	n.each(func(s *node) {
		if !s.is("ser") || at >= len(c.Series) || helps(s) {
			return
		}
		x := &c.Series[at]
		at++
		f := &x.Fixed
		if v := s.kid("tx").kid("v"); v != nil {
			f.Name = v.text
		}
		for _, k := range s.kids {
			lit := k.kid("numLit")
			if lit == nil {
				lit = k.kid("strLit")
			}
			count, _ := strconv.Atoi(lit.kid("ptCount").get("val"))
			if lit == nil || count < 1 || count > grid.MaxRows {
				continue
			}
			texts := make([]string, count)
			for _, pt := range lit.kids {
				if i, err := strconv.Atoi(pt.get("idx")); pt.is("pt") && err == nil && i >= 0 && i < count && pt.kid("v") != nil {
					texts[i] = pt.kid("v").text
				}
			}
			switch local(k.name) {
			case "cat", "xVal":
				f.Categories = texts
			case "val", "yVal":
				for _, t := range texts {
					v, err := strconv.ParseFloat(strings.TrimSpace(t), 64)
					if err != nil {
						v = math.NaN()
					}
					f.Values = append(f.Values, v)
				}
			}
		}
	})
}

// helps tells a series that is not among those of a chart (grid.Chart.Helpers).
func helps(ser *node) bool {
	f := ser.kid("val").kid("numRef").kid("f")
	return f != nil && isHelper(f.text)
}

// fix gives a series the values a chart holds itself, as Excel writes them.
func (s *SeriesSight) fix(f grid.FixedSeries) {
	quoted := func(t string) string { return `"` + strings.ReplaceAll(t, `"`, `""`) + `"` }
	if f.Name != "" && s.Name == "" {
		s.Name = quoted(f.Name)
	}
	if f.Categories != nil && s.Categories == "" {
		var all []string
		for _, t := range f.Categories {
			all = append(all, quoted(t))
		}
		s.Categories = "{" + strings.Join(all, ",") + "}"
	}
	if f.Values != nil && s.Values == "" {
		var all []string
		for _, v := range f.Values {
			t := "#N/A"
			if !math.IsNaN(v) {
				t = strconv.FormatFloat(v, 'g', -1, 64)
			}
			all = append(all, t)
		}
		s.Values = "{" + strings.Join(all, ",") + "}"
	}
}
