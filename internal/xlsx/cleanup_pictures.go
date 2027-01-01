package xlsx

import (
	"bytes"
	"errors"
	"fmt"
	"strconv"
	"strings"
)

// Only the finished sheets tell us which pictures still have an owner.
// A copy can share every link of the chain with its original. A drawing
// may independently own the very same media file.
func (o *opening) cleanPictures(parts map[string][]byte) (bool, error) {
	if o.rel(richValueType) == "" {
		return false, nil
	}
	read := func(part string) (*node, error) {
		if b, ok := parts[strings.ToLower(part)]; ok {
			return readNode(b)
		}
		b, err := o.p.readSized(part)
		if err != nil {
			return nil, err
		}
		return readNode(b)
	}
	shapes, err := read(o.rel(richShapeType))
	if err != nil {
		return false, err
	}
	picture := false
	for _, s := range children(shapes, "s") {
		if s.get("t") == "_localImage" || s.get("t") == "_webimage" {
			picture = true
		}
	}
	if !picture {
		return false, nil
	}
	meta, err := read(o.rel(metadataType))
	if err != nil {
		return false, err
	}
	values, err := read(o.rel(richValueType))
	if err != nil {
		return false, err
	}
	var links *node
	linkPart := o.rel("/richValueRel")
	if linkPart != "" {
		if links, err = read(linkPart); err != nil {
			return false, err
		}
	}
	d := richLists(meta, values, shapes, links)
	used := map[*node]bool{}
	refs, err := o.pictureRefs(d, used)
	if err != nil {
		return false, err
	}
	change, err := d.markPictures(used)
	if err != nil || !change {
		return false, err
	}
	// Renumber each independent list, following the old pointers even
	// when the producer put them in different orders.
	pos := map[*node]int{}
	compact := func(root *node, list []*node, base int) int {
		n := 0
		for _, item := range list {
			if used[item] {
				pos[item] = base + n
				n++
			}
		}
		root.keep(func(item *node) bool { return used[item] || len(list) == 0 || !item.is(local(list[0].name)) })
		if root.has("count") {
			root.set("count", strconv.Itoa(n))
		}
		return n
	}
	vm := meta.kid("valueMetadata")
	if compact(vm, d.blocks, 1) == 0 {
		meta.keep(func(n *node) bool { return n != vm })
	}
	compact(d.records, d.future, 0)
	nvals := compact(values, d.rv, 0)
	nlinks := compact(links, d.rel, 0)
	for _, b := range d.blocks {
		if used[b] {
			for _, rc := range children(b, "rc") {
				if f := d.record(rc); f != nil {
					rc.set("v", strconv.Itoa(pos[f]))
				}
			}
		}
	}
	for _, f := range d.future {
		if used[f] {
			richBinding(f).set("i", strconv.Itoa(pos[d.value(f)]))
		}
	}
	ids := map[string]bool{}
	for _, v := range d.rv {
		if !used[v] {
			continue
		}
		if link := d.image(v); link != nil {
			ids[link.get("id")] = true
			d.field(v, imageKey).text = strconv.Itoa(pos[link])
		}
	}

	if err = o.renumberPictures(refs, pos, parts); err != nil {
		return false, err
	}
	drop := map[string]bool{}
	if nlinks == 0 {
		drop[linkPart] = true
	} else {
		parts[strings.ToLower(linkPart)] = links.part()
		relPart := relsOf(linkPart)
		rels, err := read(relPart)
		if err != nil {
			return false, err
		}
		rels.keep(func(r *node) bool { return !strings.HasSuffix(r.get("Type"), "/image") || ids[r.get("Id")] })
		parts[strings.ToLower(relPart)] = rels.part()
	}
	if nvals == 0 {
		drop[o.rel(richValueType)], drop[o.rel(richShapeType)], drop[o.rel("/rdRichValueTypes")] = true, true, true
		meta.keep(func(n *node) bool { return n != d.records })
		for _, t := range d.types {
			used[t] = t.get("name") != richValueMeta
		}
		if compact(meta.kid("metadataTypes"), d.types, 1) == 0 {
			drop[o.rel(metadataType)] = true
		} else {
			for _, list := range []*node{vm, meta.kid("cellMetadata")} {
				for _, b := range children(list, "bk") {
					for _, rc := range children(b, "rc") {
						t := indexed(d.types, rc.get("t"), 1)
						if !used[t] {
							return false, unsupportedPicture
						}
						rc.set("t", strconv.Itoa(pos[t]))
					}
				}
			}
		}
	} else {
		parts[strings.ToLower(o.rel(richValueType))] = values.part()
	}
	if !drop[o.rel(metadataType)] {
		parts[strings.ToLower(o.rel(metadataType))] = meta.part()
	}
	if len(drop) > 0 {
		part := relsOf(o.wbPath)
		rels, err := read(part)
		if err != nil {
			return false, err
		}
		remove := map[string]bool{}
		for _, r := range o.rels {
			if drop[r.Target] {
				remove[r.ID] = true
			}
		}
		rels.keep(func(r *node) bool { return !remove[r.get("Id")] })
		parts[strings.ToLower(part)] = rels.part()
	}
	return true, nil
}

var unsupportedPicture = errors.New("cannot safely remove a picture with shared or unsupported rich data; clear it in Excel")

// Keep the positions rather than writing whole worksheet trees. Even a
// workbook with a picture on every row has very few bytes to change.
type pictureRef struct {
	start, end int
	bk         *node
	vm         int
}

func (o *opening) pictureRefs(d *richData, used map[*node]bool) (map[string][]pictureRef, error) {
	refs := map[string][]pictureRef{}
	for _, part := range o.sheets {
		b, err := o.p.readSized(part)
		if err != nil {
			return nil, err
		}
		if !bytes.Contains(b, []byte("vm")) {
			continue
		}
		err = walkSaved(b, func(x *scanner, start, end int) {
			if x.kind != startToken || string(x.name) != "c" {
				return
			}
			if v := x.attr("vm"); v != nil {
				if bk := indexed(d.blocks, string(v), 1); bk != nil {
					vm, _ := strconv.Atoi(string(v))
					used[bk] = true
					refs[part] = append(refs[part], pictureRef{start, end, bk, vm})
				} else if string(v) != "0" {
					used[nil] = true
				}
			}
		})
		if err != nil {
			return nil, err
		}
	}

	return refs, nil
}

func (d *richData) markPictures(used map[*node]bool) (bool, error) {
	// Only collect picture values. Other kinds may have owners outside
	// the sheet cells, including rich values that point to each other.
	gone := map[*node]bool{}
	for _, b := range d.blocks {
		for _, rc := range children(b, "rc") {
			f := d.record(rc)
			v := d.value(f)
			switch d.shape(v).get("t") {
			case "_localImage", "_webimage":
				if !used[b] {
					gone[b] = true
					continue
				}
			}
			if f != nil {
				used[f] = true
				used[v] = true
			}
		}
	}
	if len(gone) == 0 {
		return false, nil
	}

	if used[nil] || d.links == nil {
		return false, unsupportedPicture
	}
	for b := range gone {
		if len(b.kids) != 1 {
			return false, unsupportedPicture
		}
	}
	// Every live rich record must be accounted for. Do not renumber
	// references in an unfamiliar rich type, e.g. a linked entity.
	for _, b := range children(d.meta.kid("cellMetadata"), "bk") {
		for _, rc := range children(b, "rc") {
			if d.record(rc) != nil {
				return false, unsupportedPicture
			}
		}
	}
	for _, v := range d.rv {
		switch d.shape(v).get("t") {
		case "_localImage":
			if d.image(v) == nil {
				return false, unsupportedPicture
			}
			if used[v] {
				used[d.image(v)] = true
			}
		case "_error":
			used[v] = true
		default:
			return false, unsupportedPicture
		}
	}
	for _, f := range d.future {
		if v := d.value(f); v == nil {
			return false, unsupportedPicture
		} else if d.shape(v).get("t") == "_error" {
			used[f] = true
		}
	}
	for _, b := range d.blocks {
		used[b] = !gone[b]
	}

	return true, nil
}

func (o *opening) renumberPictures(refs map[string][]pictureRef, pos map[*node]int, parts map[string][]byte) error {
	for part, list := range refs {
		b, err := o.p.readSized(part)
		if err != nil {
			return err
		}
		var out []byte
		at := 0
		for _, ref := range list {
			now := pos[ref.bk]
			if now == ref.vm {
				continue
			}
			if ref.start < at || ref.end > len(b) || ref.end <= ref.start {
				return unsupportedPicture
			}
			head := b[ref.start:ref.end]
			start, end, ok := attrSpan(head, "vm")
			if !ok || now == 0 {
				return unsupportedPicture
			}
			out = append(out, b[at:ref.start+start]...)
			out = fmt.Appendf(out, ` vm="%d"`, now)
			at = ref.start + end
		}
		if at != 0 {
			parts[strings.ToLower(part)] = append(out, b[at:]...)
		}
	}

	return nil
}
