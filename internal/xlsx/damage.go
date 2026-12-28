package xlsx

import (
	"bytes"
	"io"
	"strings"

	"github.com/eemax/sheets/internal/work"
)

// The worksheet and shared string readers check tags as they go. The
// other XML parts may be read only in part, or only during an edit.
// Validate their structure here so a read and an edit see the same file.
func (p *pkg) checkParts(checked map[string]bool) {
	for name, f := range p.files {
		if checked[name] || !workbookXML(name) {
			continue
		}
		work.Poll()
		vml := strings.HasSuffix(name, ".vml")
		if err := p.readPart(name, func(x *scanner) error { return checkPart(x, vml) }); err != nil {
			if _, ok := err.(unsupportedEncoding); ok {
				p.broken.note(f.Name, err.Error()+". Save a copy with UTF-8 XML first")
			} else {
				p.broken.malformed(f.Name)
			}
		}
	}
}

func checkPart(x *scanner, vml bool) error {
	if x.dec == nil && x.buf == nil {
		x.buf = make([]byte, 4096)
	}
	for {
		err := x.next()
		if err == io.EOF {
			if x.depth == 0 && len(x.tags) != 0 && !x.torn {
				return nil
			}
			return io.ErrUnexpectedEOF
		}
		if err != nil {
			return err
		}
		// Excel writes HTML line breaks in VML labels, sometimes
		// without an end tag. Keep checking the containing drawing.
		if vml && x.kind == endToken {
			for x.depth > 1 && strings.EqualFold(x.tags[x.depth-1], "br") && x.tags[x.depth-1] != string(x.qualified) {
				x.depth--
			}
		}
		x.match()
		if x.torn {
			return io.ErrUnexpectedEOF
		}
	}
}

// Neither the plain scanner nor RawToken pairs tags. Keep the names at
// each depth so repeated tags cost no allocations. A sheet may be read
// in pieces, starting or ending inside sheetData.
func (x *scanner) match() {
	switch x.kind {
	case startToken:
		if x.depth == 0 && len(x.tags) != 0 {
			x.torn = true
		}
		if x.depth == len(x.tags) {
			x.tags = append(x.tags, string(x.qualified))
		} else if x.tags[x.depth] != string(x.qualified) {
			x.tags[x.depth] = string(x.qualified)
		}
		x.depth++
	case endToken:
		if x.depth == 0 {
			x.torn = true
			return
		}
		x.depth--
		x.torn = x.torn || x.tags[x.depth] != string(x.qualified)
	case textToken:
		if x.depth == 0 && len(bytes.TrimSpace(bytes.TrimPrefix(x.text, []byte("\xef\xbb\xbf")))) != 0 {
			x.torn = true
		}
	}
}
