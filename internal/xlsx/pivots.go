package xlsx

import (
	"encoding/xml"
	"fmt"
	"path"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

type xPivotCache struct {
	CacheID string `xml:"cacheId,attr"`
	ID      string `xml:"id,attr"`
}

// pivot reads the location and follows the link to the cache, not its
// records. Some writers link the cache only by its id in the workbook.
func (p *pkg) pivot(part string, caches []xPivotCache, byID map[string]xRel) grid.Pivot {
	pv := grid.Pivot{Part: part}
	var def struct {
		Name     string `xml:"name,attr"`
		CacheID  string `xml:"cacheId,attr"`
		Location struct {
			Ref  string `xml:"ref,attr"`
			Rows int    `xml:"rowPageCount,attr"`
			Cols int    `xml:"colPageCount,attr"`
		} `xml:"location"`
	}
	if err := p.decode(part, &def); err != nil {
		pv.Problem = "cannot read its definition"
		return pv
	}
	pv.Name = def.Name
	loc := def.Location
	r, err := grid.ParseRange(loc.Ref)
	if err != nil || r.R1 == 0 {
		pv.Problem = "has no readable location"
		return pv
	}
	if loc.Rows > 0 {
		r.R1 = max(1, r.R1-min(loc.Rows, grid.MaxRows)-1) // and the row between
		// Each filter has a label and a value, with a gap between pairs.
		r.C2 = min(grid.MaxCols, max(r.C2, r.C1+3*min(loc.Cols, grid.MaxCols)-2))
	}
	pv.Range = r
	cache := ""
	rels, _ := p.rels(relsOf(part), path.Dir(part))
	for _, rel := range rels {
		if strings.HasSuffix(rel.Type, "/pivotCacheDefinition") {
			cache = rel.Target
			break
		}
	}
	if cache == "" {
		for _, c := range caches {
			if c.CacheID == def.CacheID {
				cache = byID[c.ID].Target
				break
			}
		}
	}
	pv.Cache = cache
	pv.Sources, pv.Problem = p.pivotSources(cache)
	return pv
}

// Stop at the end of cacheSource: the fields after it may hold a second
// copy of all the data. External sources are not sheets of this workbook.
func (p *pkg) pivotSources(cache string) ([]grid.PivotSource, string) {
	f, err := p.open(cache)
	if err != nil {
		return nil, "has no readable source cache"
	}
	defer f.Close()
	d := xml.NewDecoder(f)
	var out []grid.PivotSource
	var kind string
	var external bool
	for {
		tok, err := d.Token()
		if err != nil {
			return nil, "has no readable cache source"
		}
		switch x := tok.(type) {
		case xml.StartElement:
			switch x.Name.Local {
			case "cacheSource":
				kind = attr(x, "type")
			case "worksheetSource", "rangeSet":
				if attr(x, "id") != "" { // r:id points to another book
					external = true
					continue
				}
				out = append(out, grid.PivotSource{Sheet: attr(x, "sheet"), Ref: attr(x, "ref"), Name: attr(x, "name"), Consolidation: x.Name.Local == "rangeSet"})
			}
		case xml.EndElement:
			if x.Name.Local == "cacheSource" {
				if len(out) == 0 && !external && (kind == "worksheet" || kind == "consolidation") {
					return nil, "has no worksheet source"
				}
				return out, ""
			}
		}
	}
}

// A file may already have two sheets attached to one definition. Never
// let a move on one of them rewrite the other sheet's location.
func canMovePivots(wb *grid.Workbook, sheet string) error {
	sh := wb.Sheet(sheet)
	if sh == nil {
		return nil
	}
	for _, p := range sh.Pivots {
		if p.Range.R1 == 0 {
			return fmt.Errorf("pivot table %s on %s %s; check its location in Excel first", p.Name, sh.Name, p.Problem)
		}
		for _, other := range wb.Sheets {
			if sh == other {
				continue
			}
			for _, q := range other.Pivots {
				if strings.EqualFold(p.Part, q.Part) {
					return fmt.Errorf("pivot table %s on %s shares its definition with %s; recreate the copy in Excel first", p.Name, sh.Name, other.Name)
				}
			}
		}
	}
	return nil
}

// checkPivot is the common boundary for edits to cells. Check the entire
// destination, not just nonempty cells or those whose value would change.
func checkPivot(sh *grid.Sheet, w *follower, r grid.Range) error {
	if sh == nil {
		return nil
	}
	for _, pv := range sh.Pivots {
		if pv.Range.R1 == 0 {
			return fmt.Errorf("pivot table %s on %s %s; check its location in Excel first", pv.Name, sh.Name, pv.Problem)
		}
		p, ok := pivotNow(sh.Name, pv, w)
		if !ok || !p.cells.Intersect(r).Empty() {
			return fmt.Errorf("%s reaches into %s; use cells outside it, or change the pivot table in Excel", grid.FormatRef(sh.Name, r), p)
		}
	}
	return nil
}

func (e *Editor) checkPivotRules(sheet string, r *grid.Range) error {
	if r == nil {
		return e.checkPivot(sheet, grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols})
	}
	return e.checkPivot(sheet, *r)
}

func (e *Editor) checkPivot(sheet string, r grid.Range) error {
	return checkPivot(e.wb.Sheet(sheet), e.patches.follow[sheet], r)
}

func (s *StreamEditor) checkPivot(sheet string, r grid.Range) error {
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.Pivots) == 0 {
		return nil
	}
	return checkPivot(sh, s.follower(sheet), r)
}

func pivotNow(sheet string, pv grid.Pivot, w *follower) (pivotAt, bool) {
	p := pivotAt{name: pv.Name, sheet: sheet, cells: pv.Range}
	if w != nil && len(w.steps) > 0 {
		if now, ok := w.place(p.cells); ok {
			p.cells = now
		} else {
			return p, false
		}
	}
	return p, true
}
