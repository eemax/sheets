package xlsx

import (
	"fmt"
	"strconv"
	"strings"
	"unicode"

	"github.com/eemax/sheets/internal/grid"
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
		r, ok := rels[s.relID()]
		if !ok || r.Target == "" || r.TargetMode == "External" {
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
		for _, table := range sh.Tables {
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
