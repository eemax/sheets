package xlsxtest

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"path"
	"strings"
)

// CheckTypes checks a workbook's [Content_Types].xml against its parts:
// every part has a type, every part named there exists, once, and every XML
// part under xl/ (sheets, notes, comment threads, tables, drawings, charts)
// has one of its own, not the plain application/xml of any .xml. Excel tells
// a part by its type, and repairs a file or drops the part without it, which
// other readers do not notice.
func CheckTypes(data []byte) error {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return err
	}
	const typesPart = "[Content_Types].xml"
	f, err := zr.Open(typesPart)
	if err != nil {
		return err
	}
	defer f.Close()
	var types struct {
		Default []struct {
			Extension   string `xml:"Extension,attr"`
			ContentType string `xml:"ContentType,attr"`
		}
		Override []struct {
			PartName    string `xml:"PartName,attr"`
			ContentType string `xml:"ContentType,attr"`
		}
	}
	if err := xml.NewDecoder(f).Decode(&types); err != nil {
		return fmt.Errorf("%s: %w", typesPart, err)
	}
	// Part names and extensions are the same in any case.
	byExt, byPart := map[string]string{}, map[string]string{}
	for _, d := range types.Default {
		byExt[strings.ToLower(d.Extension)] = d.ContentType
	}
	for _, o := range types.Override {
		name := strings.ToLower(o.PartName)
		if _, twice := byPart[name]; twice {
			return fmt.Errorf("%s: %s has two types", typesPart, o.PartName)
		}
		byPart[name] = o.ContentType
	}
	there := map[string]bool{}
	for _, zf := range zr.File {
		if zf.Name == typesPart || strings.HasSuffix(zf.Name, "/") {
			continue
		}
		name := "/" + strings.ToLower(zf.Name)
		there[name] = true
		typ, ok := byPart[name]
		if !ok {
			typ = byExt[strings.TrimPrefix(path.Ext(name), ".")]
		}
		if typ == "" || typ == "application/xml" && strings.HasPrefix(name, "/xl/") {
			return fmt.Errorf("%s: %s has no content type of its own (%q)", typesPart, zf.Name, typ)
		}
	}
	for _, o := range types.Override {
		if !there[strings.ToLower(o.PartName)] {
			return fmt.Errorf("%s: a type for %s, a part the file does not hold", typesPart, o.PartName)
		}
	}
	return nil
}
