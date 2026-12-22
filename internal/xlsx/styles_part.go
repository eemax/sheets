package xlsx

import (
	"archive/zip"
	"bytes"
	"strings"
)

// plainStyles is a styles part with the format every cell of a file without
// one has, as Excel shows it.
const plainStyles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
	`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
	`<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
	`<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
	`<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
	`<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
	`<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
	`<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`

const (
	stylesPart = "xl/styles.xml"
	stylesType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
	stylesCT   = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
)

// withStyles gives a file without a styles part one, for editing: the format
// allows none, but then no cell can take a format (a date typed, say). A file
// that has one, or that is not laid out as expected, comes back as it is.
func withStyles(data []byte) []byte {
	if bytes.Contains(data, []byte(stylesPart)) { // names stand uncompressed in a zip
		return data
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data // not ours to judge; the reader reports it
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil || !strings.HasPrefix(wbPath, "xl/") || strings.Count(wbPath, "/") != 1 || p.files[stylesPart] != nil {
		return data
	}
	rels, err := p.rels(relsPath, "xl")
	if err != nil {
		return data
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/styles") {
			return data
		}
	}
	add := map[string][2]string{
		"[content_types].xml":     {"</Types>", `<Override PartName="/` + stylesPart + `" ContentType="` + stylesCT + `"/>`},
		strings.ToLower(relsPath): {"</Relationships>", `<Relationship Id="rIdSheetsStyles" Type="` + stylesType + `" Target="styles.xml"/>`},
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	write := func(name string, b []byte) error {
		w, err := zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
		if err == nil {
			_, err = w.Write(b)
		}
		return err
	}
	for _, zf := range zr.File {
		el, ok := add[strings.ToLower(zf.Name)]
		if !ok {
			if copyRaw(zw, zf) != nil {
				return data
			}
			continue
		}
		b, err := p.read(zf.Name)
		if err != nil || !bytes.Contains(b, []byte(el[0])) {
			return data
		}
		if !strings.HasPrefix(el[1], "<Override") || !bytes.Contains(b, []byte(`"/`+stylesPart+`"`)) {
			b = bytes.Replace(b, []byte(el[0]), []byte(el[1]+el[0]), 1)
		}
		if write(zf.Name, b) != nil {
			return data
		}
	}
	if write(stylesPart, []byte(plainStyles)) != nil || zw.Close() != nil {
		return data
	}
	return out.Bytes()
}
