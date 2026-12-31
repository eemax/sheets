package xlsx

import (
	"strings"
)

// InheritedCleanup describes debris already present before an edit. A
// comparison with the original matters: a string the edit itself removed
// is accounted for by the edit, not an extra change. Share the unpacked
// rows with the feature and change checks. Never return the deleted text.
func (u *Unpacked) InheritedCleanup() []string {
	o, err := openPackage(u.data)
	if err != nil {
		return nil
	}
	o.p.shared = u
	parts := map[string][]byte{}
	if o.cleanParts(parts, nil) != nil || o.cleanLinks(parts) != nil || o.cleanTexts(parts, nil) != nil {
		return nil
	}
	var orphan, links, comments bool
	for name, data := range parts {
		switch {
		case data == nil:
			orphan = true
		case strings.HasPrefix(name, "xl/externallinks/"):
			links = true
		case strings.HasPrefix(name, "xl/comments") || strings.HasPrefix(name, "xl/worksheets/_rels/"):
			comments = true
		}
	}
	var what []string
	if orphan {
		what = append(what, "unreferenced workbook parts")
	}
	if _, ok := parts[strings.ToLower(o.rel("/sharedStrings"))]; ok {
		what = append(what, "unused shared text")
	}
	if links {
		what = append(what, "unused linked values")
	}
	if comments {
		what = append(what, "unused link or comment information")
	}
	if _, ok := parts["docprops/app.xml"]; ok {
		what = append(what, "stale document titles")
	}
	return what
}
