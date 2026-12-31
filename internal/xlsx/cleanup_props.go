package xlsx

import (
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// HeadingPairs divides TitlesOfParts into consecutive groups. A sheet can
// occur twice: as a worksheet, and qualifying one or more named ranges.
// Keep the producer's choice of which names to list, not e.g. the hidden
// names the editor uses to record styles.
func (o *opening) cleanProps(n *node, before []byte) bool {
	titles := n.kid("TitlesOfParts").kid("vector")
	counts := n.kid("HeadingPairs").kid("vector")
	if titles == nil || counts == nil || len(titles.kids) == 0 || len(counts.kids) == 0 || len(counts.kids)%2 != 0 {
		return false
	}
	// Prefer explicit headings to inferring them from titles: a name
	// and a worksheet (or chart) may be spelled exactly alike.
	var labels []string
	var sheetGroup, rangeGroup bool
	for i := 0; i < len(counts.kids); i += 2 {
		label := counts.kids[i].kid("lpstr")
		if label == nil {
			label = counts.kids[i].kid("lpwstr")
		}
		if label == nil {
			return false
		}
		kind := strings.ToLower(label.text)
		labels = append(labels, kind)
		sheetGroup = sheetGroup || kind == "worksheets"
		rangeGroup = rangeGroup || kind == "named ranges"
	}
	var book, was xWorkbook
	var changes map[string]string
	// The common case lists only worksheets. Skip the defined names,
	// of which there can be thousands, and opening the old file.
	if len(labels) == 1 && sheetGroup {
		var err error
		if book.Sheets, err = o.p.sheetList(o.wbPath); err != nil {
			return false
		}
	} else {
		if o.p.decode(o.wbPath, &book) != nil {
			return false
		}
		if len(before) != 0 {
			if old, err := openPackage(before); err == nil && old.p.decode(old.wbPath, &was) != nil {
				return false
			}
		}
		changes = rangeTitleChanges(was, book, titles.kids)
	}

	worksheets := map[string]bool{}
	for _, r := range o.rels {
		if strings.HasSuffix(r.Type, "/worksheet") {
			worksheets[r.ID] = true
		}
	}
	var names []string
	have := map[string]bool{}
	for _, sheet := range book.Sheets {
		if worksheets[sheet.relID()] {
			names = append(names, sheet.Name)
			have[sheet.Name] = true
		}
	}
	for _, sheet := range was.Sheets {
		if worksheets[sheet.relID()] {
			have[sheet.Name] = true
		}
	}

	var kept, groups []*node
	first := 0
	changed := false
	for i, kind := range labels {
		count := counts.kids[2*i+1].kid("i4")
		if count == nil {
			return false
		}
		size, err := strconv.Atoi(count.text)
		if err != nil || size < 0 || size > len(titles.kids)-first {
			return false
		}
		items := titles.kids[first : first+size]
		first += size
		start := len(kept)
		// Excel localizes the headings. Recognize a group by its
		// members too, including a worksheet whose name just changed.
		if kind != "worksheets" && kind != "named ranges" && kind != "charts" {
			for _, item := range items {
				if !sheetGroup && have[item.text] {
					kind = "worksheets"
					break
				}
				if _, ok := changes[rangeTitleKey(item.text)]; !rangeGroup && ok {
					kind = "named ranges"
				}
			}
		}
		switch kind {
		case "worksheets":
			sheetGroup = true
			for j, name := range names {
				if j < size && items[j].text == name {
					kept = append(kept, items[j])
				} else {
					kept = append(kept, textNode(titles.kids[0].name, name))
					changed = true
				}
			}
		case "named ranges":
			rangeGroup = true
			for _, item := range items {
				if title, ok := changes[rangeTitleKey(item.text)]; ok {
					changed = true
					if title == "" {
						continue
					}
					item.text = title
				}
				kept = append(kept, item)
			}
		default:
			kept = append(kept, items...)
		}
		if now := len(kept) - start; now != size {
			changed = true
			if now == 0 {
				continue
			}
			count.text = strconv.Itoa(now)
		}
		groups = append(groups, counts.kids[2*i:2*i+2]...)
	}
	if !changed || first != len(titles.kids) {
		return false
	}
	titles.kids, counts.kids = kept, groups
	titles.set("size", strconv.Itoa(len(kept)))
	counts.set("size", strconv.Itoa(len(groups)))
	return true
}

// Producers write both quoted and plain sheet names here. The last !
// separates the name from its scope, even in 'One! Two'!Print_Area.
func rangeTitleKey(title string) string {
	title = strings.ToLower(title)
	i := strings.LastIndexByte(title, '!') + 1
	scope := title[:i]
	if i >= 3 && scope[0] == '\'' && scope[i-2] == '\'' {
		scope = strings.ReplaceAll(scope[1:i-2], "''", "'") + "!"
	}
	return scope + strings.TrimPrefix(title[i:], "_xlnm.")
}

// A blank replacement removes the title. Only remove a name known to
// have gone: another writer may have listed things we don't recognize.
func rangeTitleChanges(was, book xWorkbook, titles []*node) map[string]string {
	type entry struct{ title, sheetID, name, ref string }
	list := func(b xWorkbook) map[string]entry {
		out := map[string]entry{}
		for _, d := range b.Names {
			if strings.HasPrefix(d.Name, recordPrefix) {
				continue
			}
			name := strings.TrimPrefix(d.Name, "_xlnm.")
			e := entry{title: name, name: name, ref: d.Ref}
			if d.LocalSheetID != "" {
				i, err := strconv.Atoi(d.LocalSheetID)
				if err != nil || i < 0 || i >= len(b.Sheets) {
					continue
				}
				e.sheetID = b.Sheets[i].SheetID
				e.title = grid.QuoteSheet(b.Sheets[i].Name) + "!" + name
			}
			out[rangeTitleKey(e.title)] = e
		}
		return out
	}
	old, live := list(was), list(book)
	// A sheet rename keeps sheetId, not necessarily localSheetId
	// (the tab's position). A name rename keeps its reference.
	type key struct{ sheetID, value string }
	byName, byRef := map[key]string{}, map[key]string{}
	for k, e := range live {
		if _, exists := old[k]; exists {
			continue
		}
		byName[key{e.sheetID, e.name}] = e.title
		if reservedName(e.name) == nil {
			ref := key{e.sheetID, e.ref}
			if _, ambiguous := byRef[ref]; ambiguous {
				byRef[ref] = ""
			} else {
				byRef[ref] = e.title
			}
		}
	}
	changes := map[string]string{}
	for k, e := range old {
		if now, ok := live[k]; ok {
			if now.title != e.title {
				changes[k] = now.title
			}
		} else if renamed := byName[key{e.sheetID, e.name}]; renamed != "" {
			changes[k] = renamed
		} else if reservedName(e.name) == nil {
			changes[k] = byRef[key{e.sheetID, e.ref}]
		} else {
			changes[k] = ""
		}
	}
	// A print setting is unambiguous even if another writer already
	// removed its definition but left its title in the file.
	for _, t := range titles {
		k := rangeTitleKey(t.text)
		if strings.HasSuffix(k, "!print_area") || strings.HasSuffix(k, "!print_titles") {
			if _, known := old[k]; !known && live[k].title == "" {
				changes[k] = ""
			}
		}
	}
	return changes
}
