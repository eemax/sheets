package xlsx

import (
	"archive/zip"
	"bytes"
	"maps"
	"regexp"
	"slices"
	"strings"
)

// sheetNames are the namespaces of a sheet's extensions, and the prefixes
// Excel writes them with, which is how they are looked for. A program may
// write any other, or none (a default namespace).
var sheetNames = map[string]string{
	"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main": "x14",
	"http://schemas.microsoft.com/office/excel/2006/main":           "xm",
}

var (
	// anyTag is a tag, or a comment, CDATA or instruction, which holds none. A
	// quoted value may hold a bare >.
	anyTag     = regexp.MustCompile(`<!--(?s:.*?)-->|<!\[CDATA\[(?s:.*?)\]\]>|<\?(?s:.*?)\?>|<[^<>?!"'](?:[^<>"']|"[^"]*"|'[^']*')*>`)
	nsDeclared = regexp.MustCompile(`\sxmlns(?::([\w.-]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')`)
)

// usualPrefixes gives what of a sheet is outside its cells (root is the
// sheet's own start tag, when b does not hold it) with those elements named as
// Excel names them. It adds the declarations that takes and removes none, so
// what else uses the old prefix still may. What it cannot read, elements that
// do not close one another, it gives back as it was.
func usualPrefixes(root, b []byte) []byte {
	b = plainTags(b)
	unusual := func(b []byte) bool {
		for uri, usual := range sheetNames {
			if !bytes.Contains(b, []byte(uri)) {
				continue
			}
			for _, m := range nsDeclared.FindAllSubmatch(b, -1) {
				if string(m[2])+string(m[3]) == uri && string(m[1]) != usual {
					return true
				}
			}
		}
		return false
	}
	if !unusual(root) && !unusual(b) {
		return b
	}
	type scope map[string]string
	declare := func(in scope, tag []byte) scope {
		ms := nsDeclared.FindAllSubmatch(tag, -1)
		if len(ms) == 0 {
			return in
		}
		out := scope{}
		for k, v := range in {
			out[k] = v
		}
		for _, m := range ms {
			out[string(m[1])] = string(m[2]) + string(m[3])
		}
		return out
	}
	base := scope{}
	if len(root) > 0 {
		base = declare(base, root)
	}
	type element struct {
		in        scope
		was, name string // as the file has it, and as written now
	}
	var open []element
	broken := false
	out := anyTag.ReplaceAllFunc(b, func(tag []byte) []byte {
		switch tag[1] {
		case '!', '?':
			return tag
		case '/':
			if len(open) == 0 { // of the sheet, begun before b
				return tag
			}
			last := open[len(open)-1]
			if string(bytes.TrimSpace(tag[2:len(tag)-1])) != last.was {
				broken = true
			}
			open = open[:len(open)-1]
			return []byte("</" + last.name + ">")
		}
		in := base
		if len(open) > 0 {
			in = open[len(open)-1].in
		}
		in = declare(in, tag)
		end := 1 + bytes.IndexAny(tag[1:], " \t\r\n/>")
		name := string(tag[1:end])
		was := name
		prefix, local, had := strings.Cut(name, ":")
		if !had {
			prefix, local = "", name
		}
		if local == "ext" { // what holds them all: declared here, they stand bare within
			for _, uri := range slices.Sorted(maps.Keys(sheetNames)) {
				usual := sheetNames[uri]
				if in[usual] == "" {
					decl := ` xmlns:` + usual + `="` + uri + `"`
					in = declare(in, []byte(decl))
					tag = append([]byte("<"+name+decl), tag[1+len(name):]...)
				}
			}
		}
		if usual := sheetNames[in[prefix]]; usual != "" && usual != prefix {
			name = usual + ":" + local
			decl := ""
			if in[usual] != in[prefix] {
				decl = ` xmlns:` + usual + `="` + in[prefix] + `"`
				in = declare(in, []byte(decl))
			}
			tag = append([]byte("<"+name+decl), tag[1+len(was):]...)
		}
		if !bytes.HasSuffix(tag, []byte("/>")) {
			open = append(open, element{in, was, name})
		}
		return tag
	})
	if broken || len(open) > 0 {
		return b
	}
	return out
}

// plainTags writes a bare > within a quoted value of a tag as &gt;, as Excel
// does, so that a tag ends at its first >, which is how tags are looked for.
// What it cannot read it gives back as it was, as it does what has none.
func plainTags(b []byte) []byte {
	if bytes.HasPrefix(b, []byte("\xff\xfe")) || bytes.HasPrefix(b, []byte("\xfe\xff")) { // UTF-16
		return b
	}
	var out []byte
	done := 0
	for i := 0; ; {
		lt := bytes.IndexByte(b[i:], '<')
		if lt < 0 || i+lt+1 >= len(b) {
			break
		}
		i += lt
		skipped := false
		for _, s := range [][2]string{{"<!--", "-->"}, {"<![CDATA[", "]]>"}, {"<?", "?>"}} {
			if b[i+1] != s[0][1] || !bytes.HasPrefix(b[i:], []byte(s[0])) {
				continue
			}
			end := bytes.Index(b[i+len(s[0]):], []byte(s[1]))
			if end < 0 {
				return b
			}
			i, skipped = i+len(s[0])+end+len(s[1]), true
			break
		}
		if skipped {
			continue
		}
		quote := byte(0)
		for i++; i < len(b); i++ {
			switch c := b[i]; {
			case c == '<':
				return b
			case quote == 0 && (c == '"' || c == '\''):
				quote = c
			case c == quote:
				quote = 0
			case c == '>' && quote != 0:
				out = append(append(out, b[done:i]...), "&gt;"...)
				done = i + 1
			}
			if quote == 0 && b[i] == '>' {
				break
			}
		}
		if i >= len(b) {
			return b
		}
	}
	if done == 0 {
		return b
	}
	return append(out, b[done:]...)
}

// startOf is a part's first element's start tag.
func startOf(b []byte) []byte {
	for len(b) > 0 {
		at := anyTag.FindIndex(b)
		if at == nil {
			break
		}
		if c := b[at[0]+1]; c != '!' && c != '?' {
			return b[at[0]:at[1]]
		}
		b = b[at[1]:]
	}
	return nil
}

// usualSheets gives a package with the sheets named so (usualPrefixes), and without a prefix
// for what Excel writes without one (unprefix), their rows and cells numbered (numberedRows), and the
// tags of the other parts plain (plainTags): the package itself when they are.
func usualSheets(data []byte) []byte {
	p, sheets, err := openPkg(data)
	if err != nil {
		return data
	}
	changed := map[string][]byte{}
	for _, part := range sheets {
		b, decoded, err := p.editorXML(part, true)
		if err != nil {
			continue
		}
		was := b
		if plain, ok := unprefix(b); ok { // what excelize does not know of a sheet is edited as text
			b = plain
		}
		b = numberedRows(b)
		head, tail := outsideCells(b)
		if now := usualPrefixes(startOf(head), tail); !bytes.Equal(now, tail) {
			b = append(bytes.Clone(b[:len(b)-len(tail)]), now...)
		}
		if decoded || !sameBytes(was, b) {
			changed[strings.ToLower(part)] = b
		}
	}
	isSheet := map[string]bool{}
	for _, part := range sheets {
		isSheet[strings.ToLower(strings.TrimPrefix(part, "/"))] = true
	}
	for name := range p.files {
		if isSheet[name] || !workbookXML(name) {
			continue
		}
		plain := strings.HasSuffix(name, ".xml") && name != "xl/sharedstrings.xml"
		if b, decoded, err := p.editorXML(name, plain); err == nil {
			now := b
			if plain {
				now = plainTags(b)
			}
			if decoded || !bytes.Equal(now, b) {
				changed[name] = now
			}
		}
	}
	return withParts(data, changed)
}

var attrSpelled = regexp.MustCompile(`\s+([^\s=<>"']+)\s*=\s*(?:"([^"]*)"|'([^']*)')`)

// spelledTags writes a part's tags as Excel does: one space before an attribute, its
// value in double quotes with no bare > in it, no blank in an end tag. What they say stays.
func spelledTags(b []byte) []byte {
	return anyTag.ReplaceAllFunc(b, func(tag []byte) []byte {
		switch tag[1] {
		case '!', '?':
			return tag
		case '/':
			return append(bytes.TrimRight(tag[:len(tag)-1:len(tag)-1], " \t\r\n"), '>')
		}
		return attrSpelled.ReplaceAllFunc(tag, func(m []byte) []byte {
			g := attrSpelled.FindSubmatch(m)
			v := g[2]
			if g[3] != nil {
				v = bytes.ReplaceAll(g[3], []byte(`"`), []byte("&quot;"))
			}
			v = bytes.ReplaceAll(v, []byte(">"), []byte("&gt;"))
			return slices.Concat([]byte(" "), g[1], []byte(`="`), v, []byte(`"`))
		})
	})
}

// spelledSheets gives a package with the tags of its sheets, their tables and the part
// that lists them written so where they are not.
func spelledSheets(data []byte) []byte {
	p, sheets, err := openPkg(data)
	if err != nil {
		return data
	}
	book, _, _, err := p.workbookParts()
	if err != nil {
		return data
	}
	changed := map[string][]byte{}
	parts := append(slices.Collect(maps.Values(sheets)), book)
	for _, part := range sheets {
		for _, t := range p.sheetParts(part).tables {
			parts = append(parts, t.part)
		}
	}
	for _, part := range parts {
		if b, err := p.readSized(part); err == nil && !asExcel(b) {
			changed[strings.ToLower(strings.TrimPrefix(part, "/"))] = spelledTags(b)
		}
	}
	return withParts(data, changed)
}

// numberedSheets gives a package with the rows and cells of its sheets numbered, and
// spelled as Excel spells them.
func numberedSheets(data []byte) []byte {
	data = spelledSheets(data)
	p, sheets, err := openPkg(data)
	if err != nil {
		return data
	}
	changed := map[string][]byte{}
	for _, part := range sheets {
		if b, err := p.readSized(part); err == nil {
			if now := numberedRows(b); !sameBytes(now, b) {
				changed[strings.ToLower(strings.TrimPrefix(part, "/"))] = now
			}
		}
	}
	return withParts(data, changed)
}

// withParts gives a package with some parts, by lower-cased name, put in place of its own.
func withParts(data []byte, changed map[string][]byte) []byte {
	if len(changed) == 0 {
		return data
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		b, ok := changed[strings.ToLower(zf.Name)]
		if !ok {
			if copyRaw(zw, zf) != nil {
				return data
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: zf.Name, Method: zip.Store})
		if err != nil {
			return data
		}
		if _, err := w.Write(b); err != nil {
			return data
		}
	}
	if zw.Close() != nil {
		return data
	}
	return out.Bytes()
}
