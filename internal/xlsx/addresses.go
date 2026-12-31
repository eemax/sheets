package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"net/url"
	"strconv"
	"strings"
	"unicode"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// A read can recover cells with a warning, but an editor may reach a
// different cell by the same address. Check the lists before a map or
// a lookup by name hides all but one entry.
func (b *brokenParts) ambiguous(format string, args ...any) {
	b.mu.Lock()
	defer b.mu.Unlock()
	if b.address == "" {
		b.address = "Ambiguous address: " + fmt.Sprintf(format, args...) + ". Sheets cannot safely edit this workbook" + repairCopy
	}
}

func (b *brokenParts) checkRels(part string, rels []xRel) {
	ids := make(map[string]bool, len(rels))
	var book bool
	for _, r := range rels {
		if ids[r.ID] {
			b.ambiguous("duplicate relationship ID %q in %s", r.ID, part)
			return
		}
		ids[r.ID] = true
		if strings.HasSuffix(r.Type, "/officeDocument") {
			if book {
				b.ambiguous("more than one workbook in %s", part)
				return
			}
			book = true
		}
	}
}

// addressKey groups names exactly as strings.EqualFold does (including
// final sigma, which strings.ToLower alone leaves distinct).
func addressKey(s string) string {
	return strings.Map(func(r rune) rune {
		key := r
		for next := unicode.SimpleFold(r); next != r; next = unicode.SimpleFold(next) {
			key = min(key, next)
		}
		return key
	}, s)
}

func (b *brokenParts) checkSheets(sheets []xSheet, rels map[string]xRel) {
	names, ids, parts := map[string]string{}, map[uint64]string{}, map[string]string{}
	for _, s := range sheets {
		k := addressKey(s.Name)
		if first, ok := names[k]; ok {
			b.ambiguous("duplicate sheet name %q (already used by %q)", s.Name, first)
			return
		}
		names[k] = s.Name
		if id, err := strconv.ParseUint(s.SheetID, 10, 32); err == nil {
			if first, ok := ids[id]; ok {
				b.ambiguous("sheets %q and %q both have sheet ID %d", first, s.Name, id)
				return
			}
			ids[id] = s.Name
		}
		// A module can have a name and sheet ID but explicitly no
		// relationship. Its name is taken, but it has no cells to edit.
		id := s.relID()
		r, ok := rels[id]
		if id == "" && !ok && s.emptyRelationship() {
			continue
		}
		if id == "" || !ok || r.Target == "" || r.TargetMode == "External" {
			b.ambiguous("sheet %q has no worksheet part in the workbook", s.Name)
			return
		}
		part := strings.ToLower(r.Target)
		if first, ok := parts[part]; ok {
			b.ambiguous("sheets %q and %q both point to %s", first, s.Name, r.Target)
			return
		}
		parts[part] = s.Name
	}
}

func relationshipID(name xml.Name) bool {
	const strict = "http://purl.oclc.org/ooxml/officeDocument/relationships"
	return name.Local == "id" && (name.Space == docRelNS || name.Space == strict)
}

func (s xSheet) emptyRelationship() bool {
	for _, a := range s.Attrs {
		if relationshipID(a.Name) {
			return a.Value == ""
		}
	}
	return false
}

// A workbook may refer to parts from extensions that xWorkbook does
// not read, such as a timeline's pivot cache. Resolve every r:id,
// whatever the prefix, without mistaking another extension's id for one.
func (p *pkg) checkWorkbookRefs(part string, data []byte, rels map[string]xRel) {
	d := xml.NewDecoder(bytes.NewReader(data))
	for {
		work.Poll()
		tok, err := d.Token()
		if err != nil {
			return // parse already decoded this part
		}
		el, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		for _, a := range el.Attr {
			if !relationshipID(a.Name) || a.Value == "" {
				continue
			}
			r, ok := rels[a.Value]
			if !ok {
				p.broken.ambiguous("%s refers to missing relationship %q", part, a.Value)
				return
			}
			if r.TargetMode != "External" && !p.hasTarget(r.Target) {
				p.broken.ambiguous("relationship %q in %s points to missing part %q", a.Value, part, r.Target)
				return
			}
		}
	}
}

func (p *pkg) hasTarget(target string) bool {
	has := func(name string) bool {
		key := strings.ToLower(name)
		_, ok := p.now[key]
		return ok || p.files[key] != nil
	}
	name, _, _ := strings.Cut(target, "#")
	if has(name) {
		return true
	}
	decoded, err := url.PathUnescape(name)
	return err == nil && decoded != name && has(decoded)
}

func (b *brokenParts) checkNames(wb *grid.Workbook) {
	names := map[[2]string]bool{}
	for _, n := range wb.Names {
		key := [2]string{n.Scope, addressKey(n.Name)}
		if names[key] {
			b.ambiguous("duplicate defined name %q in the same scope", n.Name)
			return
		}
		names[key] = true
	}
	tables := map[string]bool{}
	for _, sh := range wb.Sheets {
		for i, table := range sh.Tables {
			work.Poll()
			key := addressKey(table.Name)
			if names[[2]string{"", key}] {
				b.ambiguous("a table and a defined name both use %q", table.Name)
				return
			}
			if tables[key] {
				b.ambiguous("duplicate table name %q", table.Name)
				return
			}
			tables[key] = true
			for j := range sh.Tables[:i] {
				other := &sh.Tables[j]
				if both := table.Range.Intersect(other.Range); !both.Empty() {
					b.ambiguous("tables %q and %q overlap at %s", other.Name, table.Name, grid.FormatRef(sh.Name, both))
					return
				}
			}
			columns := map[string]bool{}
			for _, col := range table.Columns {
				key := addressKey(col)
				if columns[key] {
					b.ambiguous("duplicate column name %q in table %q", col, table.Name)
					return
				}
				columns[key] = true
			}
		}
	}
}

// A tab without a relationship still reserves its name, but it
// cannot be the target of an edit.
func (e *Editor) tabName(name string) (actual string, hasPart bool) {
	for i, n := range e.f.GetSheetList() {
		if strings.EqualFold(n, name) {
			return n, e.f.beside().WorkBook.Sheets.Sheet[i].ID != ""
		}
	}
	return "", false
}
