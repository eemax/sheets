package xlsx

import "strconv"

// A cell can hold what its own element has no room for: a picture placed in it, a
// stock or a country. It says #VALUE! there and points (vm) to parts of the workbook
// that no sheet names, by three lists. These do not come.

const (
	richPicture = "picture placed in a cell"
	richOther   = "linked data type"
)

// richCell notes what a cell that says #VALUE! holds.
func (b *bringing) richCell(vm, at string) {
	b.richLost(b.richKind(vm), at)
}

func (b *bringing) richLost(kind, at string) {
	if kind == "" {
		return
	}
	if b.apart == nil {
		b.apart = map[string][]string{}
	}
	b.apart[kind] = append(b.apart[kind], at)
}

// richKind is what the vm-th value of the other workbook's metadata is; "" for an
// error with more said of it, which is an error here too.
func (b *bringing) richKind(vm string) string {
	if b.rich == nil {
		b.rich = map[string]*node{}
		for _, name := range []string{"metadata.xml", "richData/rdrichvalue.xml", "richData/rdrichvaluestructure.xml"} {
			raw, err := b.src.p.read("xl/" + name)
			if err != nil {
				continue
			}
			if n, err := readNode(raw); err == nil {
				b.rich[name] = n
			}
		}
	}
	nth := func(n *node, i string, from int) *node {
		at, err := strconv.Atoi(i)
		if n == nil || err != nil || at < from || at-from >= len(n.kids) {
			return nil
		}
		return n.kids[at-from]
	}
	kid := func(n *node, name string) *node {
		if n == nil {
			return nil
		}
		return n.kid(name)
	}
	get := func(n *node, name string) string {
		if n == nil {
			return ""
		}
		return n.get(name)
	}
	meta := b.rich["metadata.xml"]
	rc := kid(nth(kid(meta, "valueMetadata"), vm, 1), "rc")
	of := get(nth(kid(meta, "metadataTypes"), get(rc, "t"), 1), "name")
	if of == "" {
		return ""
	}
	value := ""
	for _, k := range meta.kids {
		if k.is("futureMetadata") && k.get("name") == of {
			if bk := nth(k, get(rc, "v"), 0); bk != nil {
				bk.each(func(r *node) {
					if r.is("rvb") {
						value = r.get("i")
					}
				})
			}
		}
	}
	rv := nth(b.rich["richData/rdrichvalue.xml"], value, 0)
	switch get(nth(b.rich["richData/rdrichvaluestructure.xml"], get(rv, "s"), 0), "t") {
	case "_error":
		return ""
	case "_localImage", "_webimage":
		return richPicture
	}
	return richOther
}
