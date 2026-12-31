package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"net/url"
	"path"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/work"
)

// Clean the final package, never the rowless copy used during an edit.
// Opening a file (including one with debris left by another writer) and
// undoing a save leave every byte alone. At the next save, only unreferenced
// data goes. In particular no sheet has to be renumbered or recompressed.
func (o *opening) cleanDeleted(before, data []byte) ([]byte, error) {
	parts := make(map[string][]byte)
	if err := o.cleanParts(parts, before); err != nil {
		return nil, fmt.Errorf("checking for leftover parts: %w", err)
	}
	if err := o.cleanLinks(parts); err != nil {
		return nil, fmt.Errorf("checking for leftover links and authors: %w", err)
	}
	if err := o.cleanTexts(parts, nil); err != nil {
		return nil, fmt.Errorf("checking for leftover text: %w", err)
	}
	if len(parts) == 0 {
		return data, nil
	}
	// Only renew an existing, valid guarantee. The workbook's references
	// to its sheets, tables, strings and external books have not changed.
	if s := o.p.stamped(); s != nil && !s.early {
		if err := o.p.restamp(parts, s.unsure); err != nil {
			return nil, err
		}
	}
	return repackParts(data, parts, true)
}

// quickEdit doesn't go through the guard again on materialization.
func cleanWritten(before, data []byte, err error) ([]byte, error) {
	if err != nil {
		return nil, err
	}
	o, err := openPackage(data)
	if err != nil {
		return nil, err
	}
	return o.cleanDeleted(before, data)
}

// Walk the same XML the reader sees, retaining byte offsets so even rich
// text, phonetics and unfamiliar extensions of live items survive verbatim.
func walkSaved(b []byte, visit func(*scanner, int, int)) error {
	x := &scanner{buf: b, end: len(b), readErr: io.EOF}
	for i := 0; ; i++ {
		if i%4096 == 0 {
			work.Poll()
		}
		start := x.pos
		if x.dec != nil {
			start = int(x.dec.InputOffset())
		}
		err := x.next()
		if err == io.EOF {
			return nil
		}
		if err == errOdd && x.dec == nil {
			// Resume with the standard decoder at a token boundary. RawToken
			// does not need namespace or nesting context from previous tokens.
			x = &scanner{dec: xml.NewDecoder(bytes.NewReader(b[start:])), pos: start}
			continue
		}
		if err != nil {
			return err
		}
		if x.dec != nil {
			end := x.pos + int(x.dec.InputOffset())
			start += x.pos
			// RawToken may have skipped a comment or processing instruction.
			if x.kind == startToken {
				start += bytes.LastIndexByte(b[start:end], '<')
			}
			visit(x, start, end)
		} else {
			visit(x, start, x.pos)
		}
	}
}

var bookNumber = regexp.MustCompile(`\[([0-9]+)\]`)

func (o *opening) cleanTexts(parts map[string][]byte, shared []byte) error {
	sst := strings.ToLower(o.rel("/sharedStrings"))
	var links []string
	if o.rel("/externalLink") != "" {
		links = o.p.linkParts()
	}
	if sst == "" && len(links) == 0 {
		return nil
	}
	var used []bool

	if sst != "" {
		var err error
		if shared == nil {
			if shared, err = o.p.readSized(sst); err != nil {
				return err
			}
		}
		items := bytes.Count(shared, []byte("<si"))
		if items == 0 && len(links) == 0 && !bytes.Contains(shared, []byte(":si")) {
			return nil
		}
		used = make([]bool, items)
	}
	inUse := make([]bool, len(links))
	scan := func(part string, cells bool) error {
		b, err := o.p.readSized(part)
		if err != nil {
			return err
		}
		if len(links) == 0 && (!bytes.Contains(b, []byte(`"s"`)) && !bytes.Contains(b, []byte("'s'")) && !bytes.Contains(b, []byte("&#"))) {
			return nil
		}
		var cell, value, formula bool
		var text []byte
		return walkSaved(b, func(x *scanner, _, _ int) {
			switch x.kind {
			case startToken:
				switch string(x.name) {
				case "c":
					cell = cells && string(x.attr("t")) == "s"
				case "v":
					value = cell
				case "f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula", "definedName":
					formula = len(links) > 0
				}
				text = text[:0]
			case textToken:
				if value || formula {
					text = append(text, x.text...)
				}
			case endToken:
				if value {
					if n, err := strconv.Atoi(string(bytes.TrimSpace(text))); err == nil && n >= 0 && n < len(shared) {
						if n >= len(used) {
							used = append(used, make([]bool, n+1-len(used))...)
						}
						used[n] = true
					}
					value = false
				}
				if formula {
					for _, m := range bookNumber.FindAllSubmatch(text, -1) {
						if n, _ := strconv.Atoi(string(m[1])); n > 0 && n <= len(inUse) {
							inUse[n-1] = true
						}
					}
					formula = false
				}
				if string(x.name) == "c" {
					cell = false
				}
			}
		})
	}
	for _, part := range o.sheets {
		if err := scan(part, true); err != nil {
			return err
		}
	}
	if len(links) > 0 {
		for key := range o.p.files {
			if patch, changed := parts[key]; changed && patch == nil {
				continue
			}
			if key == strings.ToLower(o.wbPath) || strings.HasSuffix(key, ".xml") && (strings.Contains(key, "/tables/") || strings.Contains(key, "/charts/") || strings.Contains(key, "/drawings/")) {
				if err := scan(key, false); err != nil {
					return err
				}
			}
		}
		for i, part := range links {
			if inUse[i] || part == "" {
				continue
			}
			b, err := o.p.readSized(part)
			if err != nil {
				return err
			}
			// Keep the relationship and its position. Later formulas still
			// refer to the other books by number.
			var from int
			err = walkSaved(b, func(x *scanner, start, end int) {
				if string(x.name) != "sheetDataSet" {
					return
				}
				if x.kind == startToken {
					from = start
				}
				if x.kind == endToken {
					parts[strings.ToLower(part)] = append(b[:from:from], b[end:]...)
				}
			})
			if err != nil {
				return err
			}
		}
	}
	if len(shared) == 0 {
		return nil
	}
	var out []byte
	var last, from, index int
	err := walkSaved(shared, func(x *scanner, start, end int) {
		if string(x.name) != "si" {
			return
		}
		if x.kind == startToken {
			from = start
		}
		if x.kind != endToken {
			return
		}
		// Retain slots, not their contents. Rewriting the indices instead
		// would touch every later string in every sheet, even untouched ones.
		if index >= len(used) || !used[index] {
			// Use the full editor's spelling. Otherwise the next edit
			// can appear to change this slot until the final cleanup,
			// too late for a held run to recognize a no-op.
			name := string(x.qualified)
			blank := "<" + name + "></" + name + ">"
			if string(shared[from:end]) != blank {
				out = append(out, shared[last:from]...)
				out = append(out, blank...)
				last = end
			}
		}
		index++
	})
	if last != 0 {
		parts[sst] = append(out, shared[last:]...)
	}
	return err
}

// Small relationship parts establish ownership. A drawing, image or
// pivot cache may have several owners. A cache index in workbook.xml
// alone does not own the cache once its last pivot table has gone.
func (o *opening) reachable(live, drop map[string]bool) error {
	cacheIDs := map[string]bool{}
	var queue []string
	add := func(name string) {
		key := strings.ToLower(name)
		if o.p.files[key] == nil && strings.Contains(name, "%") {
			if decoded, err := url.PathUnescape(name); err == nil {
				key = strings.ToLower(decoded)
			}
		}
		if !live[key] {
			live[key] = true
			queue = append(queue, key)
		}
	}
	add("") // other package relationships can also own a drawing
	add(o.wbPath)
	for _, part := range o.sheets {
		add(part)
	}
	var book xWorkbook
	owners := map[string]bool{}
	var caches []xRel
	for _, r := range o.rels {
		if strings.HasSuffix(r.Type, "/pivotCacheDefinition") {
			caches = append(caches, r)
		}
	}
	if len(caches) > 0 {
		data, err := o.p.readSized(o.wbPath)
		if err != nil {
			return err
		}
		if err := xml.Unmarshal(data, &book); err != nil {
			return err
		}
		root, err := readNode(data)
		if err != nil {
			return err
		}
		// A timeline, slicer or future extension may name the same
		// relationship outside the ordinary pivotCaches index.
		index := root.kid("pivotCaches")
		for _, n := range root.kids {
			if n == index {
				continue
			}
			n.each(func(v *node) {
				for _, a := range v.attrs {
					if strings.HasSuffix(a.name, ":id") {
						owners[a.value] = true
					}
				}
			})
		}
	}
	walk := func() error {
		for len(queue) > 0 {
			part := queue[0]
			queue = queue[1:]
			name := relsOf(part)
			if part == "" {
				name = "_rels/.rels"
			}
			if o.file(name) == nil {
				continue
			}
			live[name] = true
			rels, err := o.p.rels(name, path.Dir(part))
			if err != nil {
				return err
			}
			for _, r := range rels {
				if r.TargetMode == "External" {
					continue
				}
				if part == strings.ToLower(o.wbPath) && strings.HasSuffix(r.Type, "/pivotCacheDefinition") && !owners[r.ID] {
					continue
				}
				if len(caches) > 0 && strings.HasSuffix(r.Type, "/pivotTable") {
					var pivot struct {
						ID string `xml:"cacheId,attr"`
					}
					if err := o.p.decode(r.Target, &pivot); err != nil {
						return err
					}
					cacheIDs[pivot.ID] = true
				}
				add(r.Target)
			}
		}
		return nil
	}
	if err := walk(); err != nil {
		return err
	}
	for _, r := range caches {
		for _, c := range book.Caches {
			if r.ID == c.ID && cacheIDs[c.CacheID] {
				add(r.Target)
			}
		}
		if !owners[r.ID] && !live[strings.ToLower(r.Target)] {
			drop[r.ID] = true
		}
	}
	return walk()
}

// An edit can disconnect a whole graph of parts, including parts not
// understood here. A part no longer reached by any owner goes with its
// last owner. Only known debris can be collected without that evidence.
func (o *opening) cleanParts(parts map[string][]byte, before []byte) error {
	live, drop := map[string]bool{}, map[string]bool{}
	if err := o.reachable(live, drop); err != nil {
		return err
	}
	change := func(part string, edit func(*node) bool) error {
		if o.file(part) == nil {
			return nil
		}
		b, err := o.p.readSized(part)
		if err != nil {
			return err
		}
		root, err := readNode(b)
		if err != nil {
			return err
		}
		if edit(root) {
			parts[strings.ToLower(part)] = root.part()
		}
		return nil
	}
	if len(drop) > 0 {
		if err := change(o.wbPath, func(n *node) bool {
			c := n.kid("pivotCaches")
			if c == nil {
				return false
			}
			c.keep(func(v *node) bool { return !drop[v.get("id")] })
			if len(c.kids) == 0 {
				n.keep(func(k *node) bool { return k != c })
			}
			return true
		}); err != nil {
			return err
		}
		if err := change(relsOf(o.wbPath), func(n *node) bool {
			n.keep(func(v *node) bool { return !drop[v.get("Id")] })
			return true
		}); err != nil {
			return err
		}
	}
	var previous map[string]bool
	for name := range o.p.files {
		if live[name] || name == "[content_types].xml" {
			continue
		}
		// Defer opening the old graph until a part actually lacks an
		// owner. Most edits leave every relationship intact.
		if previous == nil && len(before) > 0 {
			previous = map[string]bool{}
			if old, err := openPackage(before); err == nil {
				if err := old.reachable(previous, map[string]bool{}); err != nil {
					return err
				}
			}
		}
		if previous[name] {
			parts[name] = nil
			continue
		}
		for _, prefix := range []string{"xl/worksheets/", "xl/comments", "xl/threadedcomments/", "xl/drawings/", "xl/charts/", "xl/pivottables/", "xl/pivotcache/", "xl/tables/", "xl/externallinks/"} {
			if strings.HasPrefix(name, prefix) {
				parts[name] = nil
				break
			}
		}
	}
	if len(parts) > 0 {
		if err := change(contentTypes, func(n *node) bool {
			before := len(n.kids)
			n.keep(func(v *node) bool {
				b, ok := parts[strings.ToLower(strings.TrimPrefix(v.get("PartName"), "/"))]
				return !ok || b != nil
			})
			return len(n.kids) != before
		}); err != nil {
			return err
		}
	}
	return change("docProps/app.xml", func(n *node) bool {
		titles := n.kid("TitlesOfParts").kid("vector")
		counts := n.kid("HeadingPairs").kid("vector")
		if titles == nil || counts == nil || len(counts.kids) < 2 {
			return false
		}
		// Excel localizes the group name. Recognize it by its members
		// too, preserving other groups (named ranges, charts) in place.
		list, err := o.p.sheetList(o.wbPath)
		if err != nil || len(titles.kids) == 0 {
			return false
		}
		worksheets := map[string]bool{}
		for _, r := range o.rels {
			if strings.HasSuffix(r.Type, "/worksheet") {
				worksheets[r.ID] = true
			}
		}
		var names []string
		have := map[string]bool{}
		for _, sheet := range list {
			if worksheets[sheet.relID()] {
				names = append(names, sheet.Name)
				have[sheet.Name] = true
			}
		}
		first := 0
		for i := 1; i < len(counts.kids); i += 2 {
			count := counts.kids[i].kid("i4")
			if count == nil {
				return false
			}
			size, err := strconv.Atoi(count.text)
			if err != nil || size < 0 || size > len(titles.kids)-first {
				return false
			}
			end := first + size
			label := counts.kids[i-1].kid("lpstr")
			belongs := label != nil && strings.EqualFold(label.text, "Worksheets")
			same := size == len(names)
			for j, k := range titles.kids[first:end] {
				belongs = belongs || have[k.text]
				same = same && k.text == names[j]
			}
			if belongs {
				if same {
					return false
				}
				now := append([]*node(nil), titles.kids[:first]...)
				for _, name := range names {
					now = append(now, textNode(titles.kids[0].name, name))
				}
				count.text = strconv.Itoa(len(names))
				titles.kids = append(now, titles.kids[end:]...)
				titles.set("size", strconv.Itoa(len(titles.kids)))
				return true
			}
			first = end
		}
		return false
	})
}
