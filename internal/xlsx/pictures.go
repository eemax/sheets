package xlsx

import (
	"crypto/sha256"
	"fmt"
	"io"
	"path"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A vm is one-based and workbook-local. In particular it is neither an
// image id nor an index into rvData. Follow the same chain on read and
// when collecting deleted pictures, including the intervening lists.
type richData struct {
	meta, values, shapes, links               *node
	types, blocks, future, rv, structure, rel []*node
	records                                   *node // futureMetadata for XLRICHVALUE
}

func children(n *node, name string) (out []*node) {
	if n != nil {
		for _, k := range n.kids {
			if k.is(name) {
				out = append(out, k)
			}
		}
	}
	return
}

func indexed(list []*node, index string, base int) *node {
	i, err := strconv.Atoi(index)
	if err != nil || i < base || i-base >= len(list) {
		return nil
	}
	return list[i-base]
}

func richLists(meta, values, shapes, links *node) *richData {
	d := &richData{meta: meta, values: values, shapes: shapes, links: links}
	d.types = children(meta.kid("metadataTypes"), "metadataType")
	d.blocks = children(meta.kid("valueMetadata"), "bk")
	for _, fm := range children(meta, "futureMetadata") {
		if fm.get("name") == richValueMeta {
			d.records = fm
			d.future = children(fm, "bk")
		}
	}
	d.rv = children(values, "rv")
	d.structure = children(shapes, "s")
	d.rel = children(links, "rel")
	return d
}

func (d *richData) record(rc *node) *node {
	if indexed(d.types, rc.get("t"), 1).get("name") != richValueMeta {
		return nil
	}
	return indexed(d.future, rc.get("v"), 0)
}

func richBinding(f *node) *node {
	for _, ext := range children(f.kid("extLst"), "ext") {
		if binding := ext.kid("rvb"); binding != nil {
			return binding
		}
	}
	return nil
}

func (d *richData) value(f *node) *node {
	return indexed(d.rv, richBinding(f).get("i"), 0)
}

func (d *richData) shape(v *node) *node { return indexed(d.structure, v.get("s"), 0) }

func (d *richData) field(v *node, name string) *node {
	for i, k := range children(d.shape(v), "k") {
		if k.get("n") == name {
			if vs := children(v, "v"); i < len(vs) {
				return vs[i]
			}
		}
	}
	return nil
}

const imageKey = "_rvRel:LocalImageIdentifier"

func (d *richData) image(v *node) *node {
	if i := d.field(v, imageKey); i != nil {
		return indexed(d.rel, i.text, 0)
	}
	return nil
}

func (d *richData) cells(images map[string]string) map[int]grid.Cell {
	out := map[int]grid.Cell{}
	for i, b := range d.blocks {
		for _, rc := range children(b, "rc") {
			v := d.value(d.record(rc))
			switch d.shape(v).get("t") {
			case "_localImage", "_webimage":
				desc := ""
				if t := d.field(v, "Text"); t != nil {
					desc = grid.UnescapedText(t.text)
				}
				id := images[d.image(v).get("id")]
				out[i+1] = grid.Cell{Kind: grid.Picture, Text: id + ":" + desc}
			case "_error":
				if x := d.field(v, "errorType"); x != nil {
					for code, n := range errorTypes {
						if x.text == strconv.Itoa(n) {
							out[i+1] = grid.Cell{Kind: grid.Error, Text: code}
						}
					}
				}
			}
		}
	}
	return out
}

// The label alone is not an identity. Hash each local image once; never
// read an external target. An unresolved picture stays a picture but is
// not a safe comparison key.
func (p *pkg) richCells(rels []xRel) map[int]grid.Cell {
	o := opening{p: p, rels: rels}
	if o.rel(richValueType) == "" {
		return nil
	}
	read := func(typ string) *node {
		part := o.rel(typ)
		if part == "" {
			return nil
		}
		raw, _ := p.read(part)
		n, _ := readNode(raw)
		return n
	}
	d := richLists(read(metadataType), read(richValueType), read(richShapeType), read("/richValueRel"))
	images := map[string]string{}
	if part := o.rel("/richValueRel"); part != "" {
		rs, _ := p.rels(relsOf(part), path.Dir(part))
		for _, r := range rs {
			if r.TargetMode == "External" || !strings.HasSuffix(r.Type, "/image") {
				continue
			}
			if reader, err := p.open(r.Target); err == nil {
				h := sha256.New()
				n, err := io.Copy(h, reader)
				reader.Close()
				if err == nil && n > 0 {
					images[r.ID] = fmt.Sprintf("%x", h.Sum(nil))
				}
			}
		}
	}
	return d.cells(images)
}

// CellPictureData visits embedded images by the same content id as the
// cells. Keep one image at a time. Skipped images are reported by render.
func CellPictureData(data []byte, visit func(id string, data []byte) bool) {
	o, err := openPackage(data)
	if err != nil {
		return
	}
	part := o.rel("/richValueRel")
	if part == "" {
		return
	}
	rels, _ := o.p.rels(relsOf(part), path.Dir(part))
	for _, r := range rels {
		if r.TargetMode == "External" || !strings.HasSuffix(r.Type, "/image") {
			continue
		}
		f := o.file(r.Target)
		if f == nil || f.UncompressedSize64 > 16<<20 {
			continue
		}
		if b, err := o.p.readSized(r.Target); err == nil && len(b) > 0 && !visit(fmt.Sprintf("%x", sha256.Sum256(b)), b) {
			return
		}
	}
}
