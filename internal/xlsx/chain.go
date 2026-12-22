package xlsx

import (
	"bytes"
	"html"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The calculation chain (xl/calcChain.xml) is Excel's own list of the cells
// that hold formulas, in the order it last computed them. Excel refuses the
// whole file when the list names a cell without a formula, and makes the list
// again when there is none (scripts/oracle asked, 2026-12-22): so every edit
// leaves it out, and the guard looks at the ones left.

const chainRel = "/calcChain"

var (
	chainOverride = regexp.MustCompile(`<(?:\w+:)?Override\b[^>]*calcChain[^>]*?(?:/>|>\s*</(?:\w+:)?Override>)`)
	chainRelEl    = regexp.MustCompile(`<(?:\w+:)?Relationship\b[^>]*/calcChain["'][^>]*?(?:/>|>\s*</(?:\w+:)?Relationship>)`)
	sheetEl       = regexp.MustCompile(`<sheet\s[^>]*>`)
	chainCell     = regexp.MustCompile(`<c\s[^>]*>`)
)

// withoutChain takes the chain out of a part that names it: the content types
// or the workbook's relationships.
func withoutChain(b []byte) []byte {
	return chainRelEl.ReplaceAll(chainOverride.ReplaceAll(b, nil), nil)
}

// chainPart is the chain's part in a package, lower case, "" without one.
func (p *pkg) chainPart() (part, relsPath string) {
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil {
		return "", ""
	}
	rels, err := p.rels(relsPath, pathDir(wbPath))
	if err != nil {
		return "", ""
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, chainRel) {
			return strings.ToLower(strings.TrimPrefix(r.Target, "/")), strings.ToLower(relsPath)
		}
	}
	return "", ""
}

// chain is what Excel refuses in the calculation chain, once for all of it.
// text gives a sheet's part.
func (o *opening) chain(text func(part string) []byte) []Refusal {
	part := o.rel(chainRel)
	if part == "" || o.file(part) == nil {
		return nil
	}
	b, err := o.p.read(part)
	if err != nil {
		return nil
	}
	b, _ = unprefix(b)
	stale := func(where, why string) []Refusal {
		return []Refusal{{Where: where, kind: "chain", part: part,
			Why: "the file's list of formula cells (calcChain) " + why, Do: "run sheets check --fix, which leaves the list out; Excel makes it again"}}
	}
	wb, err := o.p.read(o.wbPath)
	if err != nil {
		return nil
	}
	wb, _ = unprefix(wb)
	names := map[string]string{}
	for _, m := range sheetEl.FindAll(wb, -1) {
		id, _ := tagAttr(m, "sheetId")
		name, _ := tagAttr(m, "name")
		names[id] = html.UnescapeString(name)
	}
	listed := map[string]map[string]bool{}
	id, n := "", 0
	for _, m := range chainCell.FindAll(b, -1) {
		if i, ok := tagAttr(m, "i"); ok {
			id = i // an entry without one is on the sheet of the one before
		}
		ref, _ := tagAttr(m, "r")
		if listed[id] == nil {
			listed[id] = map[string]bool{}
		}
		listed[id][ref] = true
		n++
	}
	if n == 0 {
		return stale("the workbook", "is empty")
	}
	for id, cells := range listed {
		name, ok := names[id]
		if !ok || o.sheets[name] == "" {
			return stale("the workbook", "names a sheet that is not there")
		}
		b := text(o.sheets[name])
		if b == nil {
			continue
		}
		areas, ok := formulaCells(b, func(ref string) { delete(cells, ref) })
		if !ok {
			continue // cells without an address: not looked at
		}
		first := ""
		for ref := range cells {
			r, c, ok := grid.ParseCell(ref)
			if ok && slices.ContainsFunc(areas, func(a grid.Range) bool { return a.Contains(r, c) }) {
				continue // a result of an array, which Excel lists too
			}
			if first == "" || ref < first {
				first = ref
			}
		}
		if first != "" {
			return stale(grid.QuoteSheet(name)+"!"+first, "names this cell, which holds no formula")
		}
	}
	return nil
}

// formulaCells calls fn with every cell of a sheet's part that holds a
// formula, and gives the ranges its arrays and data tables fill. ok is false
// when a cell with a formula has no address of its own.
func formulaCells(b []byte, fn func(ref string)) (areas []grid.Range, ok bool) {
	for i := 0; ; {
		k := bytes.Index(b[i:], []byte("<f"))
		if k < 0 || i+k+2 >= len(b) {
			return areas, true
		}
		i += k + 2
		if c := b[i]; c != '>' && c != '/' && c != ' ' && c != '\n' && c != '\t' && c != '\r' {
			continue
		}
		at := bytes.LastIndex(b[:i], []byte("<c "))
		end := -1
		if at >= 0 {
			end = bytes.IndexByte(b[at:i], '>')
		}
		if end < 0 {
			return nil, false
		}
		ref, ok := tagAttr(b[at:at+end], "r")
		if !ok {
			return nil, false
		}
		fn(ref)
		if e := bytes.IndexByte(b[i:], '>'); e > 0 {
			if t, _ := tagAttr(b[i-2:i+e], "t"); t == "array" || t == "dataTable" {
				over, _ := tagAttr(b[i-2:i+e], "ref")
				if rg, err := grid.ParseRange(over); err == nil {
					areas = append(areas, rg)
				}
			}
		}
	}
}
