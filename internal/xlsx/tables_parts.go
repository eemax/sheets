package xlsx

import (
	"bytes"
	"fmt"
	"path"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The parts of Excel tables made and taken away in the session: excelize
// writes the package without them, or with them, and serialize sets it right.

const (
	tableRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
	tableCT  = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
	docRelNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)

var (
	tablePartsEl = regexp.MustCompile(`(?s)<tableParts\b[^>]*/>|<tableParts\b[^>]*>(.*?)</tableParts>`)
	tablePartEl  = regexp.MustCompile(`<tablePart\b[^>]*?(?:/>|>\s*</tablePart>)`)
	relEl        = regexp.MustCompile(`<Relationship\b[^>]*?(?:/>|>\s*</Relationship>)`)
	ctOverride   = regexp.MustCompile(`<Override\b[^>]*?(?:/>|>\s*</Override>)`)
	anyIDAttr    = regexp.MustCompile(`:id="([^"]*)"`)
)

// attachTables adds the parts of new tables to the package and takes those of
// tables that went out of it.
func attachTables(pt *patches, p *pkg, list *[]zipPart, byName map[string]int, sheets map[string]string) error {
	if len(pt.goneTables) > 0 {
		for _, part := range sheets {
			if err := detachTables(pt.goneTables, p, *list, byName, part); err != nil {
				return err
			}
		}
		if i, ok := byName["[Content_Types].xml"]; ok {
			(*list)[i].data = ctOverride.ReplaceAllFunc((*list)[i].data, func(m []byte) []byte {
				if pt.goneTables[strings.ToLower(strings.TrimPrefix(tagText(m, " PartName"), "/"))] {
					return nil
				}
				return m
			})
		}
		kept := (*list)[:0]
		for _, zp := range *list {
			if !pt.goneTables[strings.ToLower(zp.name)] {
				kept = append(kept, zp)
			}
		}
		*list = kept
		clear(byName)
		for i, zp := range kept {
			byName[zp.name] = i
		}
	}
	if len(pt.newTables) > 0 {
		// A sheet copied has the original's relationships, its tables' too.
		for _, part := range sheets {
			dropStrayTables(*list, byName, part)
		}
	}
	for _, t := range pt.tables {
		low := strings.ToLower(t.part)
		if !pt.newTables[low] {
			continue
		}
		tn, ok := t.now(pt.rangeRewrites)
		if !ok {
			continue // gone with its cells
		}
		sheet, ok := "", false
		for name, part := range sheets {
			if strings.EqualFold(name, tn.sheet) {
				sheet, ok = part, true
			}
		}
		if !ok {
			continue // gone with its sheet
		}
		data, ok := pt.tableXML[low]
		if !ok {
			if data, ok = tablePartNow(t, pt.rangeRewrites); !ok {
				data = t.xml
			}
		}
		ct, ok := byName["[Content_Types].xml"]
		if !ok {
			return fmt.Errorf("the workbook has no list of content types")
		}
		(*list)[ct].data = beforeEnd((*list)[ct].data, "Types", `<Override PartName="/`+t.part+`" ContentType="`+tableCT+`"/>`)
		dir := path.Dir(sheet)
		relsPath := path.Join(dir, "_rels", path.Base(sheet)+".rels")
		ri, ok := byName[relsPath]
		if !ok {
			ri = len(*list)
			byName[relsPath] = ri
			*list = append(*list, zipPart{relsPath, []byte(xmlHead + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`)})
		}
		id := ""
		for n := 1; ; n++ {
			if id = fmt.Sprintf("rId%d", n); !bytes.Contains((*list)[ri].data, []byte(`"`+id+`"`)) {
				break
			}
		}
		target := "../tables/" + path.Base(t.part)
		if dir != "xl/worksheets" {
			target = "/" + t.part
		}
		(*list)[ri].data = beforeEnd((*list)[ri].data, "Relationships", `<Relationship Id="`+id+`" Type="`+tableRel+`" Target="`+target+`"/>`)
		si := byName[sheet]
		(*list)[si].data = addTablePart((*list)[si].data, id)
		byName[t.part] = len(*list)
		*list = append(*list, zipPart{t.part, data})
	}
	return nil
}

// dropStrayTables takes the tables a sheet does not list off its
// relationships.
func dropStrayTables(list []zipPart, byName map[string]int, sheet string) {
	ri, ok := byName[path.Join(path.Dir(sheet), "_rels", path.Base(sheet)+".rels")]
	si, ok2 := byName[sheet]
	if !ok || !ok2 || !bytes.Contains(list[ri].data, []byte(tableRel+`"`)) {
		return
	}
	lists := map[string]bool{}
	for _, el := range tablePartEl.FindAll(tablePartsEl.Find(list[si].data), -1) {
		if g := anyIDAttr.FindSubmatch(el); g != nil {
			lists[string(g[1])] = true
		}
	}
	list[ri].data = relEl.ReplaceAllFunc(list[ri].data, func(m []byte) []byte {
		if tagText(m, " Type") == tableRel && !lists[tagText(m, " Id")] {
			return nil
		}
		return m
	})
}

// detachTables takes the tables that went out of one sheet and its
// relationships.
func detachTables(gone map[string]bool, p *pkg, list []zipPart, byName map[string]int, sheet string) error {
	dir := path.Dir(sheet)
	relsPath := path.Join(dir, "_rels", path.Base(sheet)+".rels")
	ri, ok := byName[relsPath]
	if !ok {
		return nil
	}
	rels, err := p.rels(relsPath, dir)
	if err != nil {
		return err
	}
	ids := map[string]bool{}
	for _, r := range rels {
		if gone[strings.ToLower(r.Target)] {
			ids[r.ID] = true
		}
	}
	if len(ids) == 0 {
		return nil
	}
	list[ri].data = relEl.ReplaceAllFunc(list[ri].data, func(m []byte) []byte {
		if ids[tagText(m, " Id")] {
			return nil
		}
		return m
	})
	si, ok := byName[sheet]
	if !ok {
		return nil
	}
	list[si].data = tablePartsEl.ReplaceAllFunc(list[si].data, func(m []byte) []byte {
		n := 0
		m = tablePartEl.ReplaceAllFunc(m, func(el []byte) []byte {
			if g := anyIDAttr.FindSubmatch(el); g != nil && ids[string(g[1])] {
				return nil
			}
			n++
			return el
		})
		if n == 0 {
			return nil
		}
		return partsCount.ReplaceAll(m, []byte(fmt.Sprintf(` count="%d"`, n)))
	})
	return nil
}

var partsCount = regexp.MustCompile(`\scount="\d+"`)

// beforeEnd puts text before a root element's end tag, opening the element
// where it holds nothing.
func beforeEnd(b []byte, root, text string) []byte {
	if i := bytes.LastIndex(b, []byte("</"+root)); i >= 0 {
		return append(append(append([]byte{}, b[:i]...), text...), b[i:]...)
	}
	if i := bytes.LastIndex(b, []byte("/>")); i >= 0 {
		return append(append([]byte{}, b[:i]...), (">" + text + "</" + root + ">")...)
	}
	return b
}

// addTablePart names a table's relationship in a sheet's part.
func addTablePart(b []byte, id string) []byte {
	el := `<tablePart xmlns:r="` + docRelNS + `" r:id="` + id + `"/>`
	if m := tablePartsEl.FindIndex(b); m != nil {
		old := b[m[0]:m[1]]
		els := tablePartEl.FindAll(old, -1)
		text := fmt.Sprintf(`<tableParts count="%d">`, len(els)+1) + string(bytes.Join(els, nil)) + el + `</tableParts>`
		return append(append(append([]byte{}, b[:m[0]]...), text...), b[m[1]:]...)
	}
	text := `<tableParts count="1">` + el + `</tableParts>`
	// Only the sheet's own extension list comes after it.
	end := bytes.LastIndex(b, []byte("</worksheet>"))
	if end < 0 {
		return b
	}
	if i := bytes.LastIndex(b[:end], []byte("</extLst>")); i >= 0 && len(bytes.TrimSpace(b[i+len("</extLst>"):end])) == 0 {
		if at := bytes.LastIndex(b[:i], []byte("<extLst")); at >= 0 {
			end = at
		}
	}
	return append(append(append([]byte{}, b[:end]...), text...), b[end:]...)
}

// rewriteCellFormulas rewrites the formulas of a sheet part's cells, each by
// where it stands, and leaves their results.
func rewriteCellFormulas(b []byte, fn func(f string, row, col int) string) []byte {
	return rewriteCells(b, func(string) bool { return true }, func(m []byte, ref string) []byte {
		if !bytes.Contains(m, []byte("<f")) {
			return m
		}
		r, c, _ := grid.ParseCell(ref)
		return rewriteFormulas(m, func(f string) string { return fn(f, r, c) })
	})
}
