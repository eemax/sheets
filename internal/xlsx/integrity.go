package xlsx

import (
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"path"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// The editors patch parts at the usual locations and write Transitional XML.
// Reading a workbook is possible even where writing it is unsafe.
func unsupportedLayout(book, space string, rels []xRel) string {
	const again = ". Save a copy as Excel Workbook (.xlsx) in Excel first"
	if strings.HasPrefix(space, "http://purl.oclc.org/ooxml/") {
		return "Sheets cannot edit Strict Open XML" + again
	}
	if book != "xl/workbook.xml" {
		return fmt.Sprintf("Sheets cannot edit a workbook stored at %q instead of xl/workbook.xml", book) + again
	}
	for _, r := range rels {
		if strings.HasPrefix(r.Type, "http://purl.oclc.org/ooxml/") {
			return "Sheets cannot edit Strict Open XML" + again
		}
		if r.TargetMode != "External" && strings.HasPrefix(r.Type, docRelNS+"/") && !strings.HasPrefix(r.Target, "xl/") {
			switch path.Base(r.Type) {
			case "worksheet", "chartsheet", "styles", "sharedStrings", "theme", "sheetMetadata", "calcChain":
				return "Sheets cannot edit workbook parts outside xl/ (" + r.Target + ")" + again
			}
		}
	}
	return ""
}

const typesFile = "[Content_Types].xml"

// integrity follows the links in both directions: a part needs a content type,
// every internal relationship needs its target and each r:id needs a relationship.
// Never take a caller's uncompressed buffer for proof of what the ZIP contains.
func (o *opening) integrity() error {
	var first error
	o.inspectPackage(func(err error) {
		if first == nil {
			first = err
		}
	})
	return first
}

// Keep going past a broken link or part. Otherwise an old problem could
// mask a second one introduced by the edit.
func (o *opening) inspectPackage(report func(error)) {
	var manifest struct {
		XMLName  xml.Name `xml:"Types"`
		Defaults []struct {
			Ext  string `xml:"Extension,attr"`
			Type string `xml:"ContentType,attr"`
		} `xml:"Default"`
		Overrides []struct {
			Name string `xml:"PartName,attr"`
			Type string `xml:"ContentType,attr"`
		} `xml:"Override"`
	}
	if err := o.p.decode(typesFile, &manifest); err != nil {
		report(fmt.Errorf("%s: %w", typesFile, err))
	}
	defaults, overrides := map[string]string{}, map[string]string{}
	for _, d := range manifest.Defaults {
		ext := strings.ToLower("." + d.Ext)
		if d.Ext == "" || d.Type == "" || defaults[ext] != "" {
			report(fmt.Errorf("missing or repeated content type for extension %q", d.Ext))
		}
		defaults[ext] = d.Type
	}
	for _, v := range manifest.Overrides {
		part := strings.TrimPrefix(strings.ToLower(v.Name), "/")
		if part == "" || v.Type == "" || overrides[part] != "" {
			report(fmt.Errorf("missing or repeated content type for %q", v.Name))
		}
		overrides[part] = v.Type
	}
	contentType := func(key string) string {
		if typ := overrides[key]; typ != "" {
			return typ
		}
		return defaults[path.Ext(key)]
	}
	links := map[string]map[string]bool{}
	root := false
	for _, f := range o.zr.File {
		key := strings.ToLower(f.Name)
		if isFolder(key) {
			continue
		}
		if o.p.files[key] != f {
			report(fmt.Errorf("duplicate part %s", f.Name))
		}
		if !strings.HasSuffix(key, ".rels") {
			continue
		}
		dir := path.Dir(path.Dir(f.Name))
		if key != "_rels/.rels" {
			source := path.Join(dir, strings.TrimSuffix(path.Base(key), ".rels"))
			if !o.p.hasTarget(source) {
				report(fmt.Errorf("%s: missing relationship source %s", f.Name, source))
			}
		}
		rels, err := o.p.rels(f.Name, dir)
		if err != nil {
			report(fmt.Errorf("%s: %w", f.Name, err))
		}
		ids := map[string]bool{}
		links[key] = ids
		for _, r := range rels {
			if r.ID == "" || ids[r.ID] || r.Type == "" || r.Target == "" {
				report(fmt.Errorf("%s: incomplete or repeated relationship %q", f.Name, r.ID))
			}
			ids[r.ID] = true
			if r.TargetMode == "External" {
				if strings.HasSuffix(r.Type, "/hyperlink") && grid.Units(r.Target) > 2079 {
					report(carriedIssue{
						subject: issueSubject{"link", "", r.Target},
						error:   fmt.Errorf("%s: link %s has %d characters, above 2079. Shorten it or use plain text", f.Name, r.ID, grid.Units(r.Target)),
					})
				}
				continue
			}
			if strings.HasSuffix(r.Type, "/hyperlink") && strings.HasPrefix(path.Base(r.Target), "#") {
				continue
			}
			if !o.p.hasTarget(r.Target) {
				report(carriedIssue{
					subject: issueSubject{"target", r.Type, r.Target},
					owner:   key,
					error:   fmt.Errorf("%s: relationship %s points to missing part %q", f.Name, r.ID, r.Target),
				})
			}
			// The default for .xml alone does not tell Excel which
			// workbook parts to open. Check their type by relationship.
			if strings.HasPrefix(r.Type, docRelNS+"/") {
				kind := path.Base(r.Type)
				switch kind {
				case "worksheet", "chartsheet", "styles", "sharedStrings", "comments", "table", "drawing", "chart", "theme":
					target := strings.ToLower(r.Target)
					if o.p.files[target] != nil && !strings.HasSuffix(contentType(target), "."+kind+"+xml") {
						report(fmt.Errorf("%s has no %s content type", r.Target, kind))
					}
				}
			}
			if key == "_rels/.rels" && strings.HasSuffix(r.Type, "/officeDocument") {
				root = true
			}
		}
	}
	if !root {
		report(errors.New("missing workbook relationship in _rels/.rels"))
	}
	for _, f := range o.zr.File {
		work.Poll()
		key := strings.ToLower(f.Name)
		if isFolder(key) {
			continue
		}
		ext := path.Ext(key)
		typ := contentType(key)
		if typ == "" && key != "[content_types].xml" {
			report(fmt.Errorf("%s has no content type", f.Name))
		}
		if strings.EqualFold(f.Name, o.wbPath) && !strings.Contains(typ, ".main+xml") {
			report(fmt.Errorf("%s has no workbook content type", f.Name))
		}
		if ext != ".xml" && ext != ".rels" && ext != ".vml" && !strings.HasSuffix(typ, "+xml") && typ != "application/xml" {
			// Reaching EOF verifies the compressed data and CRC of media
			// and VBA, without retaining another copy of either.
			r, err := f.Open()
			if err == nil {
				_, err = io.Copy(io.Discard, r)
				r.Close()
			}
			if err != nil {
				report(fmt.Errorf("%s: %w", f.Name, err))
			}
			continue
		}
		b, err := o.p.raw(f.Name)
		if err == nil {
			if !workbookXML(key) && ext != ".rels" {
				err = checkPayloadXML(b, links[relsOf(key)])
			} else {
				// Excel also writes HTML line breaks inside VML text boxes.
				if ext == ".vml" && bytes.Contains(b, []byte("<br>")) && !bytes.Contains(b, []byte("</br>")) {
					b = bytes.ReplaceAll(b, []byte("<br>"), []byte("<br/>"))
				}
				err = checkXML(b, links[relsOf(key)])
			}
			if ids, ok := err.(missingIDs); ok {
				for _, id := range ids {
					report(carriedIssue{
						subject: issueSubject{"reference", typ + "|" + id.use, id.value},
						owner:   key,
						error:   fmt.Errorf("%s: missing relationship %q", f.Name, id.value),
					})
				}
				err = nil
			}
			if err == nil {
				partLimits(b, typ, func(problem error) {
					report(fmt.Errorf("%s: %w", f.Name, problem))
				})
			}
		}
		if err != nil {
			report(fmt.Errorf("%s: %w", f.Name, err))
		}
	}
}

const xmlURI = "http://www.w3.org/XML/1998/namespace"

type binding struct {
	depth       int
	prefix, uri string
}
type xmlScope struct {
	names    [][]byte
	bindings []binding
	ids      map[string]bool
	missing  missingIDs
	root     bool
}

func (x *xmlScope) resolve(prefix []byte) (string, error) {
	if len(prefix) == 0 {
		return "", nil
	}
	if string(prefix) == "xml" {
		return xmlURI, nil
	}
	for i := len(x.bindings) - 1; i >= 0; i-- {
		if x.bindings[i].prefix == string(prefix) {
			return x.bindings[i].uri, nil
		}
	}
	return "", fmt.Errorf("undeclared XML prefix %q", prefix)
}

func (x *xmlScope) start(name []byte, attrs []scanAttr) error {
	if len(x.names) == 0 {
		if x.root {
			return errors.New("multiple XML roots")
		}
		x.root = true
	}
	x.names = append(x.names, name)
	for _, a := range attrs {
		if (string(a.prefix) == "xmlns" || len(a.prefix) == 0 && string(a.name) == "xmlns") && string(a.value) == "http://www.w3.org/2000/xmlns/" {
			return errors.New("reserved XML namespace")
		}
		if string(a.prefix) == "xmlns" {
			if len(a.value) == 0 || string(a.name) == "xmlns" || (string(a.name) == "xml") != (string(a.value) == xmlURI) {
				return fmt.Errorf("invalid namespace for %s", a.name)
			}
			x.bindings = append(x.bindings, binding{len(x.names), string(a.name), string(a.value)})
		}
	}
	if i := bytes.IndexByte(name, ':'); i >= 0 {
		if _, err := x.resolve(name[:i]); err != nil {
			return err
		}
	}
	for i, a := range attrs {
		uri := ""
		if string(a.prefix) != "xmlns" {
			var err error
			if uri, err = x.resolve(a.prefix); err != nil {
				return err
			}
			if uri == docRelNS || uri == "http://purl.oclc.org/ooxml/officeDocument/relationships" || uri == "urn:schemas-microsoft-com:office:office" && string(a.name) == "relid" {
				if len(a.value) != 0 && !x.ids[string(a.value)] {
					use := local(string(name)) + "@" + string(a.name)
					x.missing = append(x.missing, missingID{use, string(a.value)})
				}
			}
		} else {
			uri = "xmlns"
		}
		for _, prev := range attrs[:i] {
			if !bytes.Equal(prev.name, a.name) {
				continue
			}
			other, _ := x.resolve(prev.prefix)
			if bytes.Equal(prev.prefix, a.prefix) || other == uri && string(prev.prefix) != "xmlns" {
				return fmt.Errorf("duplicate XML attribute %s", a.name)
			}
		}
	}
	return nil
}

func (x *xmlScope) end(name []byte) error {
	n := len(x.names)
	if n == 0 || !bytes.Equal(x.names[n-1], name) {
		return fmt.Errorf("unexpected closing tag %s", name)
	}
	for len(x.bindings) > 0 && x.bindings[len(x.bindings)-1].depth == n {
		x.bindings = x.bindings[:len(x.bindings)-1]
	}
	x.names = x.names[:n-1]
	return nil
}

// A missing relationship is independent of well-formedness. Continue
// through the part so a missing id cannot hide a second fault.
type missingID struct{ use, value string }
type missingIDs []missingID

func (ids missingIDs) Error() string { return fmt.Sprintf("missing relationship %q", ids[0].value) }

func (x *xmlScope) finish() error {
	if !x.root || len(x.names) != 0 {
		return errors.New("incomplete XML")
	}
	if len(x.missing) > 0 {
		return x.missing
	}
	return nil
}

// Scan the ordinary spelling without allocating per cell. RawToken handles
// comments, CDATA and unusual spellings. Token alone accepts unbound prefixes.
func checkXML(b []byte, ids map[string]bool) error {
	b = bytes.TrimPrefix(b, []byte("\xef\xbb\xbf"))
	x := xmlScope{ids: ids}
	s := scanner{buf: b, end: len(b), readErr: io.EOF}
	for step := 0; ; step++ {
		if step%4096 == 0 {
			work.Poll()
		}
		if s.pos == len(b) && !s.closing {
			return x.finish()
		}
		at := s.pos
		err := s.next()
		if err == errOdd {
			return detailedXML(b, ids, false)
		}
		if err != nil {
			return err
		}
		if (at != 0 && at < len(b) && b[at] == '<' && bytes.HasPrefix(b[at:], []byte("<?xml "))) ||
			at == 0 && bytes.Count(s.raw(), []byte("<?xml ")) > 1 {
			return errors.New("misplaced XML declaration")
		}
		switch s.kind {
		case startToken:
			err = x.start(s.qualified, s.attrs)
		case endToken:
			err = x.end(s.qualified)
		case textToken:
			if len(x.names) == 0 && len(bytes.TrimSpace(s.text)) != 0 {
				return errors.New("text outside XML root")
			}
		}
		if err != nil {
			return err
		}
	}
}

// Embedded applications and custom XML may use a different encoding,
// XML 1.1 or an internal DTD. Check a decoded view only. Never read an
// external resource or expand an entity's replacement text.
var xml11 = regexp.MustCompile(`^(<\?xml\s+version\s*=\s*["'])1\.1(["'])`)
var declaredEntity = regexp.MustCompile(`<!ENTITY\s+([^%\s]+)\s+`)

func checkPayloadXML(b []byte, ids map[string]bool) error {
	r, changed, err := xmlText(bytes.NewReader(b))
	if err != nil {
		return err
	}
	if changed {
		b, err = io.ReadAll(r)
		if err != nil {
			return err
		}
	}
	b = bytes.TrimPrefix(b, []byte("\xef\xbb\xbf"))
	if xml11.Match(b) {
		b = xml11.ReplaceAll(b, []byte("${1}1.0${2}"))
	}
	return detailedXML(b, ids, true)
}

func detailedXML(b []byte, ids map[string]bool, allowDTD bool) error {
	d := xml.NewDecoder(bytes.NewReader(b))
	x := xmlScope{ids: ids}
	name := func(n xml.Name) []byte {
		if n.Space != "" {
			return []byte(n.Space + ":" + n.Local)
		}
		return []byte(n.Local)
	}
	for {
		work.Poll()
		at := d.InputOffset()
		t, err := d.RawToken()
		if err == io.EOF {
			return x.finish()
		}
		if err != nil {
			return err
		}
		switch v := t.(type) {
		case xml.StartElement:
			attrs := make([]scanAttr, len(v.Attr))
			for i, a := range v.Attr {
				attrs[i] = scanAttr{prefix: []byte(a.Name.Space), name: []byte(a.Name.Local), value: []byte(a.Value)}
			}
			err = x.start(name(v.Name), attrs)
		case xml.EndElement:
			err = x.end(name(v.Name))
		case xml.CharData:
			if len(x.names) == 0 && len(bytes.TrimSpace(v)) != 0 {
				return errors.New("text outside XML root")
			}
		case xml.ProcInst:
			if strings.EqualFold(v.Target, "xml") && at != 0 {
				return errors.New("misplaced XML declaration")
			}
		case xml.Directive:
			if !allowDTD || x.root || !bytes.HasPrefix(v, []byte("DOCTYPE ")) {
				return errors.New("unexpected XML directive")
			}
			allowDTD = false
			d.Entity = map[string]string{}
			for _, entity := range declaredEntity.FindAllSubmatch(v, -1) {
				d.Entity[string(entity[1])] = "?"
			}
		}
		if err != nil {
			return err
		}
	}
}

func verifySave(data []byte) error {
	return verifyChange(nil, data, nil)
}

// A note, tip or link can move, and a copy may repeat it. Compare the
// actual value, never its position in a list, address or displayed length.
// A dangling relationship also has an owner. A new part can inherit the
// problem from a copy, but one existing part cannot excuse another's
// broken link just because both use e.g. rId1.
type issueSubject struct {
	kind, role, value string
}

type carriedIssue struct {
	error
	subject issueSubject
	owner   string
}

// Only inspect the input if the finished package has problems.
func inheritedProblems(old *opening, problems []error) error {
	fixed := map[string]int{}
	carried := map[issueSubject]map[string]bool{}
	old.inspectPackage(func(problem error) {
		var c carriedIssue
		if !errors.As(problem, &c) {
			fixed[problem.Error()]++
			return
		}
		if carried[c.subject] == nil {
			carried[c.subject] = map[string]bool{}
		}
		carried[c.subject][c.owner] = true
	})
	for _, problem := range problems {
		var c carriedIssue
		if errors.As(problem, &c) {
			owners := carried[c.subject]
			if owners == nil || !owners[c.owner] && old.file(c.owner) != nil {
				return problem
			}
			continue
		}
		// Package-wide and structural errors stay tied to the original
		// part and occurrence, including duplicate declarations.
		key := problem.Error()
		if fixed[key] == 0 {
			return problem
		}
		fixed[key]--
	}
	return nil
}

func verifyChange(before, data []byte, warn func(string)) error {
	out, err := openPackage(data)
	if err == nil {
		var problems []error
		out.inspectPackage(func(e error) { problems = append(problems, e) })
		if len(problems) == 0 {
			return nil
		}
		err = problems[0]
		if len(before) > 0 {
			if old, e := openPackage(before); e == nil {
				err = inheritedProblems(old, problems)
			}
		}
		if err == nil && warn != nil {
			warn("Workbook already had this issue: " + problems[0].Error() + ". Run sheets check for details")
		}
	}
	if err != nil {
		return fmt.Errorf("the workbook this would save cannot be read back: %w. Nothing was saved%s", err, repairCopy)
	}
	return nil
}

// These limits apply to whole lists or whole strings, including text
// split over several runs. They cannot be checked on each run or cell
// separately. The readers of typed values check them before serialization.
func partLimits(b []byte, typ string, report func(error)) {
	switch {
	case strings.HasSuffix(typ, ".styles+xml"):
		plain, _ := unprefix(b)
		if n := countIn(plain, "cellXfs", "xf"); n > maxCellStyles {
			report(styleLimit(n, maxCellStyles))
		}
	case strings.HasSuffix(typ, ".worksheet+xml"):
		_, tail := outsideCells(b)
		if tail == nil {
			tail = b
		}
		if !bytes.Contains(tail, []byte("hyperlink")) {
			return
		}
		n := 0
		err := walkSaved(tail, func(s *scanner, _, _ int) {
			if s.kind != startToken || string(s.name) != "hyperlink" {
				return
			}
			n++
			tip := s.attr("tooltip")
			if len(tip) > 255 && grid.Units(string(tip)) > 255 {
				report(carriedIssue{
					subject: issueSubject{"tip", "", string(tip)},
					error:   fmt.Errorf("link at %s has a %d character tip, above 255. Shorten the tip or use a note", s.attr("ref"), grid.Units(string(tip))),
				})
			}
		})
		if err != nil {
			report(err)
		}
		if n > maxLinks {
			report(fmt.Errorf("%d links exceed the limit of %d. Split the sheet", n, maxLinks))
		}
	case strings.HasSuffix(typ, ".sharedStrings+xml"), strings.HasSuffix(typ, ".comments+xml"):
		if len(b) <= maxCellText {
			return
		}
		var units, index int
		var in, phonetic bool
		var text bytes.Buffer
		err := walkSaved(b, func(s *scanner, _, _ int) {
			switch s.kind {
			case startToken, endToken:
				switch string(s.name) {
				case "si", "comment":
					if s.kind == startToken {
						units = 0
						text.Reset()
						index++
					} else if units > maxCellText {
						kind := "note"
						if string(s.name) == "si" {
							kind = "shared string"
						}
						report(carriedIssue{
							subject: issueSubject{kind, "", text.String()},
							error:   fmt.Errorf("%s %d has %d characters, above 32,767. Split or shorten the text", kind, index, units),
						})
					}
				case "rPh":
					phonetic = s.kind == startToken
				case "t":
					in = s.kind == startToken && !phonetic
				}
			case textToken:
				if in {
					run := grid.UnescapedText(string(s.text))
					units += grid.Units(run)
					text.WriteString(run)
				}
			}
		})
		if err != nil {
			report(err)
		}
	}
}
