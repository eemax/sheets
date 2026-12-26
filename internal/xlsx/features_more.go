package xlsx

import (
	"html"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Kinds of feature that few files have. What a sheet holds that is none of
// these, nor a cell, its look or a line's size, check --against does not
// compare; docs/what-follows.md lists what that is.
const (
	FeatureSparkline = "sparkline"
	FeatureNote      = "note"
	FeatureLink      = "link"
	FeatureFilter    = "filter"
	FeaturePivot     = "pivot_table"
	FeatureBreak     = "page_break"
	FeatureProtected = "protected_range"
	FeatureScenario  = "scenario"
	FeatureSlicer    = "slicer"
)

// WithCells tells whether a feature is part of the cells it is on: deleted
// with them, it is not lost, as their values are not.
func (f Feature) WithCells() bool {
	switch f.Kind {
	case FeatureSparkline, FeatureNote, FeatureLink, FeatureFilter, FeatureBreak, FeatureProtected, FeatureScenario, FeaturePivot:
		return true
	}
	return false
}

var (
	autoFilterTag  = element("autoFilter")
	filterColumnEl = element("filterColumn")
	protectedEl    = element("protectedRange")
	sheetLinkEl    = regexp.MustCompile(`<(?:\w+:)?hyperlink\b[^>]*>`)
	xmFormula      = regexp.MustCompile(`<xm:f>([^<]*)</xm:f>`)
	sqrefIn        = regexp.MustCompile(`<xm:sqref>([^<]*)</xm:sqref>`)
	relIDAttr      = regexp.MustCompile(`\s\w+:id="([^"]*)"`)
)

// moreFeatures lists those kinds of a sheet: what of it is outside its cells,
// and the parts it leads to.
func (p *pkg) moreFeatures(sheet string, outside []byte, parts sheetParts) []Feature {
	s := string(outside)
	var out []Feature
	add := func(kind, where, what string, reads ...string) {
		out = append(out, Feature{Kind: kind, Sheet: sheet, Where: where, What: what, Series: reads})
	}
	if strings.Contains(s, "sparklineGroup") {
		for _, g := range sparkGroup.FindAllString(s, -1) {
			a := attrsOf(openTag.FindString(g))
			kind := map[string]string{"column": "column", "stacked": "win/loss"}[a["type"]]
			if kind == "" {
				kind = "line"
			}
			// One for each cell: some of a group may go.
			for _, one := range sparkOne.FindAllString(g, -1) {
				at := sqrefIn.FindStringSubmatch(one)
				if at == nil {
					continue
				}
				data := ""
				if f := xmFormula.FindStringSubmatch(one); f != nil {
					data = html.UnescapeString(f[1])
				}
				add(FeatureSparkline, strings.TrimSpace(at[1]), kind+" sparkline", data)
			}
		}
	}
	if strings.Contains(s, "hyperlink") {
		for _, tag := range sheetLinkEl.FindAllString(s, -1) {
			a := attrsOf(tag)
			to := html.UnescapeString(a["location"])
			if id := relIDAttr.FindStringSubmatch(tag); id != nil && parts.links[id[1]] != "" {
				if to != "" {
					to = "#" + to
				}
				to = parts.links[id[1]] + to
			}
			if a["ref"] != "" && to != "" {
				add(FeatureLink, a["ref"], "to "+to)
			}
		}
	}
	if at, what := filterWhat(s); what != "" {
		add(FeatureFilter, at, what)
	}
	for across, re := range map[bool]*regexp.Regexp{false: breakLists[false], true: breakLists[true]} {
		for _, list := range re.FindAllString(s, 1) {
			for _, brk := range breakEl.FindAllString(list, -1) {
				a := attrsOf(brk)
				if a["man"] != "1" && a["man"] != "true" {
					continue // Excel's own, worked out anew
				}
				// It is above the row (left of the column) after the one it names.
				n, err := strconv.Atoi(a["id"])
				if err != nil || n < 1 {
					continue
				}
				if across {
					add(FeatureBreak, grid.ColName(n+1)+":"+grid.ColName(n+1), "page break left of it")
				} else {
					add(FeatureBreak, strconv.Itoa(n+1)+":"+strconv.Itoa(n+1), "page break above it")
				}
			}
		}
	}
	for _, m := range protectedEl.FindAllString(s, -1) {
		a := attrsOf(openTag.FindString(m))
		add(FeatureProtected, a["sqref"], html.UnescapeString(a["name"]))
	}
	for _, m := range scenarioEl.FindAllString(s, -1) {
		var cells []string
		for _, c := range inputCellsEl.FindAllString(m, -1) {
			cells = append(cells, attrsOf(openTag.FindString(c))["r"])
		}
		add(FeatureScenario, strings.Join(cells, " "), html.UnescapeString(attrsOf(openTag.FindString(m))["name"]))
	}
	for _, n := range p.notesOf(parts, nil) {
		kind := "note "
		if n.Thread {
			kind = "comment "
		}
		add(FeatureNote, grid.CellName(n.Row, n.Col), kind+strconv.Quote(grid.Truncate(strings.Join(strings.Fields(n.Text), " "), 60)))
	}
	for _, part := range parts.pivots {
		if b, err := p.read(part); err == nil {
			name := attrsOf(string(wholeRoot.Find(b)))["name"]
			where := ""
			if l := pivotLocation.Find(b); l != nil {
				where = attrsOf(string(l))["ref"]
			}
			add(FeaturePivot, where, html.UnescapeString(name))
		}
	}
	for _, part := range parts.slicers {
		if b, err := p.read(part); err == nil {
			for _, tag := range slicerTag.FindAllString(string(b), -1) {
				// It has its place in the drawing, as a shape does.
				add(FeatureSlicer, "", html.UnescapeString(attrsOf(tag)["name"]))
			}
		}
	}
	return out
}

var (
	wholeRoot     = regexp.MustCompile(`<[A-Za-z][^>]*>`)
	pivotLocation = regexp.MustCompile(`<(?:\w+:)?location\b[^>]*>`)
	slicerTag     = regexp.MustCompile(`<(?:\w+:)?slicer\b[^>]*>`)
	controlOf     = regexp.MustCompile(`<(?:\w+:)?control\b[^>]*>`)
	formControl   = regexp.MustCompile(`<(?:\w+:)?formControlPr\b[^>]*>`)
	controlRefs   = regexp.MustCompile(`\sfmla(?:Link|Range|Group|Txbx)="([^"]*)"`)
)

// linkControls says of the shapes that are controls (a check box, a list)
// which cells they are linked to.
func (p *pkg) linkControls(drawn []Feature, outside []byte, parts sheetParts) {
	if len(parts.controls) == 0 {
		return
	}
	for _, tag := range controlOf.FindAllString(string(outside), -1) {
		id := relIDAttr.FindStringSubmatch(tag)
		name := attrsOf(tag)["name"]
		if id == nil || name == "" || parts.controls[id[1]] == "" {
			continue
		}
		b, err := p.read(parts.controls[id[1]])
		if err != nil {
			continue
		}
		var cells []string
		for _, m := range controlRefs.FindAllStringSubmatch(string(formControl.Find(b)), -1) {
			cells = append(cells, html.UnescapeString(m[1]))
		}
		for i := range drawn {
			if f := &drawn[i]; f.Kind == FeatureShape && len(f.Series) == 0 && f.What == html.UnescapeString(name) {
				f.Series = cells
				break
			}
		}
	}
}

// filterWhat tells what the first filter of a part is, and over what; "" where there is none.
func filterWhat(part string) (at, what string) {
	m := autoFilterTag.FindString(part)
	if m == "" {
		return "", ""
	}
	what = "filter buttons"
	if n := len(filterColumnEl.FindAllString(m, -1)); n > 0 {
		what = "filter on " + strconv.Itoa(n) + " column"
		if n > 1 {
			what += "s"
		}
	}
	return attrsOf(openTag.FindString(m))["ref"], what
}
