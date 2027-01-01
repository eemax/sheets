package xlsx

import "strings"

// Removing a floating picture can leave its relationship in the drawing.
// Take it out only if the drawing used to name it and no longer does.
// cleanParts can then tell whether some other part owns the same media.
func (o *opening) cleanDrawingPictures(parts map[string][]byte, before []byte) (bool, error) {
	var old *opening
	changed := false
	for name, f := range o.p.files {
		if !strings.HasPrefix(name, "xl/drawings/") || !strings.HasSuffix(name, ".xml") {
			continue
		}
		rels := relsOf(name)
		if o.file(rels) == nil {
			continue
		}
		if data, ok := parts[rels]; ok && data == nil {
			continue // the entire drawing is going
		}
		if old == nil {
			var err error
			if old, err = openPackage(before); err != nil {
				return false, nil // no earlier drawing to compare with
			}
		}
		if was := old.file(name); was == nil || was.CRC32 == f.CRC32 && was.UncompressedSize64 == f.UncompressedSize64 {
			continue
		}
		root, err := o.picturePart(parts, rels)
		if err != nil {
			return false, err
		}
		images := map[string]*node{}
		for _, r := range children(root, "Relationship") {
			if r.get("Type") == docRelNS+"/image" && r.get("TargetMode") != "External" {
				images[r.get("Id")] = r
			}
		}
		if len(images) == 0 {
			continue
		}
		// A copy may reuse the id. So may a fill or an extension. Keep
		// every id still mentioned, regardless of the element or prefix.
		err = o.drawingLinks(name, func(_, id string) { delete(images, id) })
		if err != nil || len(images) == 0 {
			continue
		}
		drop := map[*node]bool{}
		err = old.drawingLinks(name, func(attr, id string) {
			if r := images[id]; attr == "embed" && r != nil {
				drop[r] = true
			}
		})
		if err == nil && len(drop) > 0 {
			root.keep(func(r *node) bool { return !drop[r] })
			parts[rels] = root.part()
			changed = true
		}
	}
	return changed, nil
}

func (o *opening) drawingLinks(name string, use func(attr, id string)) error {
	b, err := o.p.readSized(name)
	if err != nil {
		return err
	}
	return walkSaved(b, func(x *scanner, _, _ int) {
		if x.kind == startToken {
			for _, a := range x.attrs {
				if a.prefixed {
					use(string(a.name), string(a.value))
				}
			}
		}
	})
}
