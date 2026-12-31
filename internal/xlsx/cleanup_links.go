package xlsx

import (
	"net/url"
	"path"
	"strconv"
	"strings"
)

// A hyperlink has to be named in its sheet. This is not true of sheet
// relationships in general: notes and pivot tables, for instance, belong
// to a sheet by the relationship alone.
func (o *opening) cleanLinks(parts map[string][]byte) error {
	read := func(key string) ([]byte, error) {
		if b, ok := parts[key]; ok || o.p.files[key] == nil {
			return b, nil
		}
		return o.p.readSized(key)
	}
	const strict = "http://purl.oclc.org/ooxml/officeDocument/relationships"
	comments := map[string]bool{}
	for _, part := range o.sheets {
		sheet := strings.ToLower(part)
		if b, ok := parts[sheet]; ok && b == nil {
			continue
		}
		rels := relsOf(sheet)
		raw, err := read(rels)
		if err != nil {
			return err
		}
		if raw == nil {
			continue
		}
		root, err := readNode(raw)
		if err != nil {
			return err
		}
		drop := map[string]*node{}
		for _, r := range root.kids {
			if !r.is("Relationship") {
				continue
			}
			switch r.get("Type") {
			case docRelNS + "/hyperlink", strict + "/hyperlink":
				drop[r.get("Id")] = r
			case docRelNS + "/comments", strict + "/comments":
				if r.get("TargetMode") == "External" {
					continue
				}
				name := strings.ToLower(r.get("Target"))
				if !strings.HasPrefix(name, "/") {
					name = path.Join(path.Dir(sheet), name)
				}
				name = strings.TrimPrefix(name, "/")
				if o.file(name) == nil && strings.Contains(name, "%") {
					if decoded, err := url.PathUnescape(name); err == nil {
						name = strings.ToLower(decoded)
					}
				}
				comments[name] = true
			}
		}
		if len(drop) == 0 {
			continue // no need to unpack the sheet
		}
		b, err := read(sheet)
		if err != nil {
			return err
		}
		if b == nil {
			continue
		}
		// A relationship may be shared or used by an extension. Look
		// for its id anywhere in the sheet, whatever the prefix.
		err = walkSaved(b, func(x *scanner, _, _ int) {
			if x.kind != startToken {
				return
			}
			for _, a := range x.attrs {
				if a.prefixed && string(a.name) == "id" {
					delete(drop, string(a.value))
				}
			}
		})
		if err != nil {
			return err
		}
		if len(drop) != 0 {
			root.keep(func(r *node) bool { return drop[r.get("Id")] != r })
			parts[rels] = root.part()
		}
	}
	for name := range comments {
		b, err := read(name)
		if err != nil {
			return err
		}
		clean, err := cleanAuthors(b)
		if err != nil {
			return err
		}
		if clean != nil {
			parts[name] = clean
		}
	}
	return nil
}

// A note names the position of its author, not the author's name. Close
// gaps in the list and renumber the references together. Touch only those
// bytes: a note can hold rich text and stand in for a comment thread.
func cleanAuthors(b []byte) ([]byte, error) {
	type author struct {
		from, to int
		used     bool
		next     int
	}
	type note struct{ from, to, id int }
	var authors []author
	var notes []note
	var depth int
	var list string
	var unknown bool
	err := walkSaved(b, func(x *scanner, start, end int) {
		switch x.kind {
		case startToken:
			depth++
			if depth == 1 && string(x.name) != "comments" {
				unknown = true
			}
			if depth == 2 {
				list = string(x.name)
			}
			if depth != 3 {
				return
			}
			switch {
			case list == "authors" && string(x.name) == "author" && len(notes) == 0:
				authors = append(authors, author{from: start})
			case list == "commentList" && string(x.name) == "comment":
				// Like the reader, take a missing authorId as zero.
				raw := x.attr("authorId")
				id, err := strconv.Atoi(strings.TrimSpace(string(raw)))
				if raw != nil && err != nil || id < 0 || id >= len(authors) {
					unknown = true
					return
				}
				authors[id].used = true
				notes = append(notes, note{start, end, id})
			case list == "authors" || list == "commentList":
				unknown = true // do not renumber around an unfamiliar entry
			}
		case endToken:
			if depth == 3 && list == "authors" && string(x.name) == "author" && len(authors) > 0 {
				authors[len(authors)-1].to = end
			}
			depth--
		}
	})
	if err != nil || unknown || depth != 0 {
		return nil, err
	}
	var out []byte
	var last, next int
	for i, a := range authors {
		if a.to <= a.from {
			return nil, nil
		}
		if a.used {
			authors[i].next = next
			next++
			continue
		}
		out = append(out, b[last:a.from]...)
		last = a.to
	}
	if last == 0 {
		return nil, nil
	}
	for _, n := range notes {
		id := authors[n.id].next
		if id == n.id {
			continue
		}
		// The tag reader gives offsets even for single quotes and
		// blanks around the equals sign.
		tag := b[n.from:n.to]
		for _, t := range vmlTags(tag) {
			for _, a := range t.attrs {
				if string(tag[a.start:a.nameEnd]) == "authorId" {
					out = append(out, b[last:n.from+a.valueStart]...)
					out = strconv.AppendInt(out, int64(id), 10)
					last = n.from + a.valueEnd
				}
			}
		}
	}
	return append(out, b[last:]...), nil
}
