package xlsx

import (
	"bufio"
	"bytes"
	"fmt"
	"io"
	"regexp"
	"strings"

	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/ianaindex"
	"golang.org/x/text/encoding/unicode"
)

type unsupportedEncoding string

func (e unsupportedEncoding) Error() string {
	return fmt.Sprintf("uses an unsupported XML encoding %q", string(e))
}

type xmlPart struct {
	io.Reader
	io.Closer
	changed bool
}

// Workbook XML is interpreted or rewritten by the editors. Other payloads,
// in particular customXml and embedded applications, travel as opaque bytes.
func workbookXML(name string) bool {
	switch name {
	case "[content_types].xml", "_rels/.rels", "docprops/app.xml", "docprops/core.xml", "docprops/custom.xml":
		return true
	}
	rest, ok := strings.CutPrefix(name, "xl/")
	if !ok || !(strings.HasSuffix(name, ".xml") || strings.HasSuffix(name, ".rels") || strings.HasSuffix(name, ".vml")) {
		return false
	}
	dir, _, nested := strings.Cut(rest, "/")
	if !nested {
		switch rest {
		case "workbook.xml", "styles.xml", "sharedstrings.xml", "metadata.xml", "connections.xml", "volatiledependencies.xml", "calcchain.xml", "xmlmaps.xml":
			return true
		}
		return strings.HasPrefix(rest, "comments")
	}
	switch dir {
	case "_rels", "worksheets", "chartsheets", "tables", "drawings", "charts", "theme",
		"comments", "threadedcomments", "persons", "ctrlprops", "pivotcache", "pivottables",
		"richdata", "namedsheetviews", "slicercaches", "externallinks", "querytables":
		return true
	}
	return false
}

var xmlEncoding = regexp.MustCompile(`\sencoding\s*=\s*["']([^"']+)["']`)

func declaredEncoding(b []byte) []int {
	if len(b) < 6 || !bytes.HasPrefix(b, []byte("<?xml")) || !bytes.ContainsAny(b[5:6], " \r\n\t") {
		return nil
	}
	head, _, _ := bytes.Cut(b, []byte("?>"))
	if !bytes.Contains(head, []byte("encoding")) || bytes.Contains(head, []byte(`encoding="UTF-8"`)) || bytes.Contains(head, []byte(`encoding="utf-8"`)) {
		return nil
	}
	return xmlEncoding.FindSubmatchIndex(head)
}

// Both byte-oriented editors must see the same text the reader checked.
// Only a part needing conversion is buffered here. A UTF-16 declaration
// is itself in UTF-16, so determine its byte order before reading it.
func xmlText(r io.Reader) (io.Reader, bool, error) {
	in := bufio.NewReaderSize(r, 256)
	head, _ := in.Peek(256) // a short part, or a read error, stays in the reader
	var enc encoding.Encoding
	switch {
	case bytes.HasPrefix(head, []byte("\xff\xfe")), bytes.HasPrefix(head, []byte("<\x00")):
		enc = unicode.UTF16(unicode.LittleEndian, unicode.UseBOM)
	case bytes.HasPrefix(head, []byte("\xfe\xff")), bytes.HasPrefix(head, []byte("\x00<")):
		enc = unicode.UTF16(unicode.BigEndian, unicode.UseBOM)
	default:
		m := declaredEncoding(head)
		if m == nil || strings.EqualFold(string(head[m[2]:m[3]]), "utf-8") {
			return in, false, nil
		}
		label := string(head[m[2]:m[3]])
		enc, _ = ianaindex.IANA.Encoding(label)
		if enc == nil {
			return nil, false, unsupportedEncoding(label)
		}
	}
	b, err := io.ReadAll(enc.NewDecoder().Reader(in))
	if err != nil {
		return nil, false, err
	}
	if m := declaredEncoding(b); m != nil {
		b = append(b[:m[0]], b[m[1]:]...)
	}
	return bytes.NewReader(b), true, nil
}

// Parts needing no tag edits, especially the shared strings, need only
// their declaration inspected unless their encoding has changed.
func (p *pkg) editorXML(name string, all bool) ([]byte, bool, error) {
	r, err := p.open(name)
	if err != nil {
		return nil, false, err
	}
	defer r.Close()
	x, _ := r.(xmlPart)
	if !x.changed && !all {
		return nil, false, nil
	}
	buf := bytes.NewBuffer(make([]byte, 0, min(p.size(name)+bytes.MinRead, 1<<26)))
	_, err = buf.ReadFrom(r)
	return buf.Bytes(), x.changed, err
}
