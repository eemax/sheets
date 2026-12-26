package xlsx

import (
	"bytes"
	"maps"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

// A cell that names a text the file does not have is unknown, and stays so: a text the
// full editor adds would otherwise get the very number it names, and the cell a text that
// was never its own.

// farText is a number no text of a file comes to.
const farText = 1 << 30

var sharedCellEl = regexp.MustCompile(`(?s)<c\b[^>]*\st="s"(?:\s[^>/]*)?>.*?</c>`)
var sharedNumber = regexp.MustCompile(`(<v(?:\s[^>]*)?>\s*)(\d+)(\s*</v>)`)

func textsMissing(layouts map[string]*layout) bool {
	for l := range maps.Values(layouts) {
		if l != nil && l.unread.texts > 0 {
			return true
		}
	}
	return false
}

// farTexts is the file with the numbers of the texts it does not have beyond all it may
// be given; nil where they are.
func farTexts(data []byte) ([]byte, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	var texts []string
	if part := p.textsPart(); part != "" {
		if texts, err = p.sharedStrings(part); err != nil {
			return nil, err
		}
	}
	parts := map[string][]byte{}
	for _, part := range slices.Sorted(maps.Values(sheets)) {
		b, err := p.read(part)
		if err != nil {
			return nil, err
		}
		now := sharedCellEl.ReplaceAllFunc(b, func(c []byte) []byte {
			return sharedNumber.ReplaceAllFunc(c, func(v []byte) []byte {
				m := sharedNumber.FindSubmatch(v)
				n, err := strconv.Atoi(string(m[2]))
				if err != nil || n < len(texts) || n >= farText {
					return v
				}
				return slices.Concat(m[1], []byte(strconv.Itoa(farText+n)), m[3])
			})
		})
		if !bytes.Equal(now, b) {
			parts[strings.ToLower(strings.TrimPrefix(part, "/"))] = now
		}
	}
	if len(parts) == 0 {
		return nil, nil
	}
	return p.repack(data, parts)
}
