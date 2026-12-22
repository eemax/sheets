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
	anyTag     = regexp.MustCompile(`<[^>?!][^>]*>`)
	nsDeclared = regexp.MustCompile(`\sxmlns(?::([\w.-]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')`)
)

// usualPrefixes gives what of a sheet is outside its cells (root is the
// sheet's own start tag, when b does not hold it) with those elements named as
// Excel names them. It adds the declarations that takes and removes none, so
// what else uses the old prefix still may.
func usualPrefixes(root, b []byte) []byte {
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
		in   scope
		name string // as written now
	}
	var open []element
	return anyTag.ReplaceAllFunc(b, func(tag []byte) []byte {
		if tag[1] == '/' {
			if len(open) == 0 {
				return tag
			}
			name := open[len(open)-1].name
			open = open[:len(open)-1]
			return []byte("</" + name + ">")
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
			open = append(open, element{in, name})
		}
		return tag
	})
}

// startOf is a part's first element's start tag.
func startOf(b []byte) []byte { return anyTag.Find(b) }

// usualSheets gives a package with the sheets named so (usualPrefixes): the
// package itself when they are.
func usualSheets(data []byte) []byte {
	p, sheets, err := openPkg(data)
	if err != nil {
		return data
	}
	changed := map[string][]byte{}
	for _, part := range sheets {
		b, err := p.readSized(part)
		if err != nil {
			continue
		}
		head, tail := outsideCells(b)
		if now := usualPrefixes(startOf(head), tail); !bytes.Equal(now, tail) {
			changed[strings.ToLower(part)] = append(bytes.Clone(b[:len(b)-len(tail)]), now...)
		}
	}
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
