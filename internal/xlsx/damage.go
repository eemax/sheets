package xlsx

import (
	"bytes"
	"fmt"
	"io"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/work"
)

// The worksheet and shared string readers check tags as they go. The
// other XML parts may be read only in part, or only during an edit.
// Validate their structure here so a read and an edit see the same file.
func (p *pkg) damagedParts(checked map[string]bool) []string {
	var bad []string
	for name, f := range p.files {
		if checked[name] || !(strings.HasSuffix(name, ".xml") || strings.HasSuffix(name, ".rels") || strings.HasSuffix(name, ".vml")) {
			continue
		}
		work.Poll()
		if err := p.readPart(name, checkPart); err != nil {
			bad = append(bad, f.Name)
		}
	}
	slices.Sort(bad)
	return bad
}

func checkPart(x *scanner) error {
	if x.dec == nil {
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

// BrokenPart is shared by the check finding and a refusal to write.
func BrokenPart(name string) string {
	return fmt.Sprintf("%s is damaged: its XML is incomplete or malformed. Repair a copy in Excel first and check what it kept", name)
}
