package xlsx

import (
	"bytes"
	"encoding/xml"
	"io"
	"strings"
)

// A node is an element of a part, its names as written, prefixes and all. What
// is written from it says the same: only the space between elements is lost.
type node struct {
	name  string
	attrs []nodeAttr
	kids  []*node
	text  string // of an element without others in it
}

type nodeAttr struct{ name, value string }

// readNode reads a part, or a piece of one with a single root.
func readNode(b []byte) (*node, error) {
	dec := xml.NewDecoder(bytes.NewReader(b))
	full := func(n xml.Name) string {
		if n.Space != "" {
			return n.Space + ":" + n.Local
		}
		return n.Local
	}
	var root *node
	var open []*node
	var text strings.Builder
	for {
		tok, err := dec.RawToken()
		if err == io.EOF {
			if root == nil || len(open) > 0 {
				return nil, io.ErrUnexpectedEOF
			}
			return root, nil
		}
		if err != nil {
			return nil, err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			n := &node{name: full(t.Name)}
			for _, a := range t.Attr {
				n.attrs = append(n.attrs, nodeAttr{full(a.Name), a.Value})
			}
			if len(open) > 0 {
				up := open[len(open)-1]
				up.kids = append(up.kids, n)
			} else if root == nil {
				root = n
			}
			open = append(open, n)
			text.Reset()
		case xml.EndElement:
			if len(open) == 0 {
				return nil, io.ErrUnexpectedEOF
			}
			if n := open[len(open)-1]; len(n.kids) == 0 {
				n.text = text.String()
			}
			open = open[:len(open)-1]
			text.Reset()
		case xml.CharData:
			text.Write(t)
		}
	}
}

// nodeValue escapes an attribute's value: a line break left as it is would be
// read as a space.
var nodeValue = strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;", `"`, "&quot;", "\n", "&#10;", "\r", "&#13;", "\t", "&#9;")

func (n *node) write(out *bytes.Buffer) {
	out.WriteByte('<')
	out.WriteString(n.name)
	for _, a := range n.attrs {
		out.WriteString(" " + a.name + `="`)
		nodeValue.WriteString(out, a.value)
		out.WriteByte('"')
	}
	if len(n.kids) == 0 && n.text == "" {
		out.WriteString("/>")
		return
	}
	out.WriteByte('>')
	for _, k := range n.kids {
		k.write(out)
	}
	if len(n.kids) == 0 {
		out.Write(xmlEscape(n.text))
	}
	out.WriteString("</" + n.name + ">")
}

func (n *node) String() string {
	var out bytes.Buffer
	n.write(&out)
	return out.String()
}

// part is n as a part of its own.
func (n *node) part() []byte {
	var out bytes.Buffer
	out.WriteString(xmlHead)
	n.write(&out)
	return out.Bytes()
}

// local is a name without its prefix.
func local(name string) string { return name[strings.LastIndexByte(name, ':')+1:] }

func (n *node) is(name string) bool { return local(n.name) == name }

// get is an attribute by its name as written, or without its prefix.
func (n *node) get(name string) string {
	if n == nil {
		return ""
	}
	for _, a := range n.attrs {
		if a.name == name {
			return a.value
		}
	}
	for _, a := range n.attrs {
		if local(a.name) == name && !strings.HasPrefix(a.name, "xmlns") {
			return a.value
		}
	}
	return ""
}

func (n *node) has(name string) bool {
	for _, a := range n.attrs {
		if a.name == name {
			return true
		}
	}
	return false
}

func (n *node) set(name, value string) {
	for i := range n.attrs {
		if n.attrs[i].name == name {
			n.attrs[i].value = value
			return
		}
	}
	n.attrs = append(n.attrs, nodeAttr{name, value})
}

func (n *node) drop(names ...string) {
	kept := n.attrs[:0:0]
	for _, a := range n.attrs {
		gone := false
		for _, x := range names {
			gone = gone || a.name == x
		}
		if !gone {
			kept = append(kept, a)
		}
	}
	n.attrs = kept
}

// kid is the first element in n of a name, whatever its prefix; nil for none.
func (n *node) kid(name string) *node {
	if n == nil {
		return nil
	}
	for _, k := range n.kids {
		if k.is(name) {
			return k
		}
	}
	return nil
}

// keep leaves in n the elements ok says yes to.
func (n *node) keep(ok func(*node) bool) {
	kept := n.kids[:0:0]
	for _, k := range n.kids {
		if ok(k) {
			kept = append(kept, k)
		}
	}
	n.kids = kept
}

// each gives fn n and every element in it, an element before those in it.
func (n *node) each(fn func(*node)) {
	fn(n)
	for _, k := range n.kids {
		k.each(fn)
	}
}

func (n *node) clone() *node {
	if n == nil {
		return nil
	}
	c := &node{name: n.name, text: n.text, attrs: append([]nodeAttr(nil), n.attrs...)}
	for _, k := range n.kids {
		c.kids = append(c.kids, k.clone())
	}
	return c
}

// el makes an element: attributes by name and value, in turn.
func el(name string, attrs ...string) *node {
	n := &node{name: name}
	for i := 0; i+1 < len(attrs); i += 2 {
		n.attrs = append(n.attrs, nodeAttr{attrs[i], attrs[i+1]})
	}
	return n
}

func (n *node) with(kids ...*node) *node {
	for _, k := range kids {
		if k != nil {
			n.kids = append(n.kids, k)
		}
	}
	return n
}
