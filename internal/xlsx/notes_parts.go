package xlsx

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"fmt"
	"html"
	"io"
	"maps"
	"path"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// excelize writes a note into xl/comments<N>.xml where N is the number in
// the name of the sheet's drawing for notes (xl/drawings/vmlDrawing<N>.vml),
// and names the parts of a sheet's first note after how many notes parts
// there are. Excel names its parts that way, mostly; openpyxl names them
// otherwise (xl/comments/comment1.xml, commentsDrawing1.vml) and points at
// them by absolute paths, which excelize turns into broken parts. So before
// excelize opens a file, its notes parts are renamed to what excelize
// expects: sheets with notes get comments<N>.xml and vmlDrawing<N>.vml for
// N = 1, 2, ..., and other drawings of the kind (form controls, header
// pictures) numbers from 1001, out of the way of new ones.

var (
	partNumber    = regexp.MustCompile(`^xl/(?:comments|drawings/vmlDrawing)(\d+)\.(?:xml|vml)$`)
	legacyDrawing = regexp.MustCompile(`<legacyDrawing\b[^>]*?\b(?:r:)?id="([^"]*)"`)
	relElem       = regexp.MustCompile(`<Relationship\b[^>]*/>|<Relationship\b[^>]*>\s*</Relationship>`)
	relAttr       = regexp.MustCompile(`\b(Id|Type|Target|TargetMode)="([^"]*)"`)
)

var typedPart = regexp.MustCompile(`\bPartName="/([^"]*)"`)

const farNumbers = 1001

// notesPlan is how a package's notes parts are renamed.
type notesPlan struct {
	rename  map[string]string            // part → new part
	targets map[string]map[string]string // sheet rels part → relationship id → new target
}

// normalizeNotes renames notes parts as excelize expects them (see above),
// returning data as it is when they are named so already.
func normalizeNotes(data []byte) ([]byte, error) {
	if !bytes.Contains(data, []byte("vmlDrawing")) && !bytes.Contains(data, []byte(".vml")) {
		return data, nil
	}
	data, err := splitNotes(data)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data, nil // not ours to judge; the reader reports it
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	plan, ok := planNotes(p, zr)
	vml := map[string][]byte{} // drawings with other prefixes, as renamed
	for _, zf := range zr.File {
		if !strings.HasSuffix(strings.ToLower(zf.Name), ".vml") {
			continue
		}
		b, err := p.read(zf.Name)
		if err != nil {
			continue
		}
		if c := canonicalVML(b); !bytes.Equal(c, b) {
			vml[zf.Name] = c
		}
	}
	if ok && len(vml) == 0 {
		return data, nil
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		if isFolder(zf.Name) {
			continue
		}
		name := zf.Name
		if to, ok := plan.rename[name]; ok {
			name = to
		}
		_, retargeted := plan.targets[zf.Name]
		_, redrawn := vml[zf.Name]
		if !retargeted && !redrawn && (zf.Name != "[Content_Types].xml" || len(plan.rename) == 0) {
			// As it is, under its new name if it has one: the sheets are
			// not unpacked.
			fh := zf.FileHeader
			fh.Name = name
			w, err := createRaw(zw, &fh)
			if err != nil {
				return nil, err
			}
			r, err := zf.OpenRaw()
			if err != nil {
				return nil, err
			}
			if _, err := io.Copy(w, r); err != nil {
				return nil, err
			}
			continue
		}
		r, err := zf.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		if t, ok := plan.targets[zf.Name]; ok {
			b = retarget(b, t)
		}
		if c, ok := vml[zf.Name]; ok {
			b = c
		}
		if zf.Name == "[Content_Types].xml" {
			// All at once: two parts may take each other's names.
			b = typedPart.ReplaceAllFunc(b, func(at []byte) []byte {
				if to, ok := plan.rename[string(typedPart.FindSubmatch(at)[1])]; ok {
					return []byte(`PartName="/` + to + `"`)
				}
				return at
			})
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(b); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// ownNotes gives a sheet notes parts of its own (its notes, their drawing
// and other drawings of the kind, its comment threads) in place of those
// mine tells are another sheet's. sheetPart, sheetXML and rels are the
// sheet's; read reads a part. It returns the relationships with their new
// targets, the parts to add, and which part each is a copy of.
func ownNotes(sheetPart string, sheetXML, rels []byte, mine func(part string) bool, read func(name string) ([]byte, bool), number int) ([]byte, []zipPart, map[string]string) {
	dir := path.Dir(sheetPart)
	legacy := ""
	if m := legacyDrawing.FindSubmatch(sheetXML); m != nil {
		legacy = string(m[1])
	}
	copyOf := map[string]string{}
	free := func(format string, n int) string {
		for ; ; n++ {
			name := fmt.Sprintf(format, n)
			if _, there := read(name); !there && copyOf[name] == "" {
				return name
			}
		}
	}
	targets := map[string]string{}
	var parts []zipPart
	comments, threads := -1, -1
	for _, el := range relElem.FindAll(rels, -1) {
		attrs := map[string]string{}
		for _, a := range relAttr.FindAllSubmatch(el, -1) {
			attrs[string(a[1])] = string(a[2])
		}
		part := strings.TrimPrefix(attrs["Target"], "/")
		if !strings.HasPrefix(attrs["Target"], "/") {
			part = path.Join(dir, attrs["Target"])
		}
		typ := path.Base(attrs["Type"])
		if typ != "comments" && typ != "vmlDrawing" && typ != "threadedComment" || mine(part) {
			continue
		}
		b, ok := read(part)
		if !ok {
			continue
		}
		name := ""
		switch {
		case typ == "comments":
			name, comments = free("xl/comments%d.xml", number), len(parts)
		case typ == "threadedComment":
			name, threads = free("xl/threadedComments/threadedComment%d.xml", number), len(parts)
		case attrs["Id"] == legacy:
			name = free("xl/drawings/vmlDrawing%d.vml", number)
		default:
			name = free("xl/drawings/vmlDrawing%d.vml", max(farNumbers, number+1))
		}
		copyOf[name] = part
		targets[attrs["Id"]] = "/" + name
		if dir == "xl/worksheets" {
			targets[attrs["Id"]] = "../" + strings.TrimPrefix(name, "xl/") // as excelize reads them
		}
		parts = append(parts, zipPart{name, b})
	}
	for _, zp := range parts {
		// A drawing's pictures.
		part := copyOf[zp.name]
		if b, ok := read(path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")); ok {
			parts = append(parts, zipPart{path.Join(path.Dir(zp.name), "_rels", path.Base(zp.name)+".rels"), b})
		}
	}
	if threads >= 0 {
		// Each thread is known by an id, which its note names too.
		name := parts[threads].name
		var pairs []string
		for _, m := range threadID.FindAllSubmatch(parts[threads].data, -1) {
			sum := sha256.Sum256([]byte(name + string(m[1])))
			pairs = append(pairs, string(m[1]), fmt.Sprintf("{%X-%X-%X-%X-%X}", sum[:4], sum[4:6], sum[6:8], sum[8:10], sum[10:16]))
		}
		for _, i := range []int{comments, threads} {
			if i >= 0 {
				parts[i].data = []byte(strings.NewReplacer(pairs...).Replace(string(parts[i].data)))
			}
		}
	}
	return retarget(rels, targets), parts, copyOf
}

var threadID = regexp.MustCompile(`<threadedComment\b[^>]*?\sid="([^"]+)"`)

// splitNotes gives each sheet notes parts of its own in a file where two
// share them: sheets saved a sheet copied with its notes so before
// 2026-12-22, and an edit of one sheet's notes would change the other's, or
// lose them. A file where none do comes back as it is.
func splitNotes(data []byte) ([]byte, error) {
	if !bytes.Contains(data, []byte(".vml")) && !bytes.Contains(data, []byte("omments")) {
		return data, nil
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data, nil // not ours to judge; the reader reports it
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return data, nil
	}
	added := map[string][]byte{}
	read := func(name string) ([]byte, bool) {
		if b, ok := added[name]; ok {
			return b, true
		}
		b, err := p.read(name)
		return b, err == nil
	}
	changed := map[string][]byte{} // relationships parts, by lower-cased name
	copyOf := map[string]string{}
	var add []zipPart
	taken := map[string]bool{}
	for _, part := range slices.SortedFunc(maps.Values(sheets), func(a, b string) int {
		if natural(a, b) {
			return -1
		} else if natural(b, a) {
			return 1
		}
		return 0
	}) {
		dir := path.Dir(part)
		relsPart := path.Join(dir, "_rels", path.Base(part)+".rels")
		list, err := p.rels(relsPart, dir)
		if err != nil {
			continue
		}
		shared := false
		for _, r := range list {
			switch path.Base(r.Type) {
			case "comments", "vmlDrawing", "threadedComment":
				shared = shared || taken[r.Target]
			}
		}
		if shared {
			raw, _ := p.read(relsPart)
			sheetXML, _ := p.read(part)
			rels, parts, from := ownNotes(part, sheetXML, raw, func(part string) bool { return !taken[part] }, read, 1)
			changed[strings.ToLower(relsPart)] = rels
			for _, zp := range parts {
				added[zp.name] = zp.data
			}
			add = append(add, parts...)
			maps.Copy(copyOf, from)
		}
		for _, r := range list {
			taken[r.Target] = true
		}
	}
	if len(changed) == 0 {
		return data, nil
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	write := func(name string, b []byte) error {
		w, err := zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
		if err != nil {
			return err
		}
		_, err = w.Write(b)
		return err
	}
	for _, zf := range zr.File {
		b, ok := changed[strings.ToLower(zf.Name)]
		if zf.Name == "[Content_Types].xml" {
			if b, err = p.read(zf.Name); err != nil {
				return nil, err
			}
			b, ok = typeCopies(b, copyOf), true
		}
		if ok {
			err = write(zf.Name, b)
		} else {
			err = copyRaw(zw, zf)
		}
		if err != nil {
			return nil, err
		}
	}
	for _, zp := range add {
		if err := write(zp.name, zp.data); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// overrideEl is a part's content type; excelize writes them <Override ...></Override>.
var overrideEl = regexp.MustCompile(`<Override\b[^>]*\bPartName="/([^"]+)"[^>]*(?:/>|>\s*</Override>)`)

// typeCopies gives parts that are copies of others the types of those.
func typeCopies(types []byte, copyOf map[string]string) []byte {
	of := map[string][]byte{}
	for _, m := range overrideEl.FindAllSubmatch(types, -1) {
		of[strings.ToLower(string(m[1]))] = m[0]
	}
	var add []byte
	for _, name := range slices.Sorted(maps.Keys(copyOf)) {
		if el := of[strings.ToLower(copyOf[name])]; el != nil {
			m := overrideEl.FindSubmatchIndex(el)
			add = slices.Concat(add, el[:m[2]], []byte(name), el[m[3]:])
		}
	}
	return bytes.Replace(types, []byte("</Types>"), append(add, "</Types>"...), 1)
}

// planNotes works out the renames; ok is true when none is needed.
func planNotes(p *pkg, zr *zip.Reader) (notesPlan, bool) {
	plan := notesPlan{rename: map[string]string{}, targets: map[string]map[string]string{}}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return plan, true
	}
	type sheetNotes struct {
		rels             string // the sheet's relationships part
		commentsID       string
		comments         string
		vmlID, vml       string
		otherVML         map[string]string // other drawings of the kind: id → part
		commentsRelative bool
		vmlRelative      bool
	}
	var order []string
	for _, part := range sheets {
		order = append(order, part)
	}
	sort.Slice(order, func(i, j int) bool { return natural(order[i], order[j]) })
	var withNotes []*sheetNotes
	var others []*sheetNotes
	taken := map[string]bool{} // parts accounted for
	for _, part := range order {
		dir := path.Dir(part)
		relsPart := path.Join(dir, "_rels", path.Base(part)+".rels")
		raw, err := p.read(relsPart)
		if err != nil {
			continue
		}
		sheetXML, err := p.read(part)
		if err != nil {
			continue
		}
		legacy := ""
		if m := legacyDrawing.FindSubmatch(sheetXML); m != nil {
			legacy = string(m[1])
		}
		sn := &sheetNotes{rels: relsPart, otherVML: map[string]string{}}
		for _, el := range relElem.FindAll(raw, -1) {
			attrs := map[string]string{}
			for _, a := range relAttr.FindAllSubmatch(el, -1) {
				attrs[string(a[1])] = string(a[2])
			}
			target := attrs["Target"]
			resolved := strings.TrimPrefix(target, "/")
			if !strings.HasPrefix(target, "/") {
				resolved = path.Clean(path.Join(dir, target))
			}
			switch {
			case strings.HasSuffix(attrs["Type"], "/comments"):
				sn.commentsID, sn.comments, sn.commentsRelative = attrs["Id"], resolved, !strings.HasPrefix(target, "/")
			case strings.HasSuffix(attrs["Type"], "/vmlDrawing"):
				if attrs["Id"] == legacy {
					sn.vmlID, sn.vml, sn.vmlRelative = attrs["Id"], resolved, !strings.HasPrefix(target, "/")
				} else {
					sn.otherVML[attrs["Id"]] = resolved
				}
			}
		}
		switch {
		case sn.comments != "" && sn.vml != "":
			withNotes = append(withNotes, sn)
			if len(sn.otherVML) > 0 { // a header's picture beside its notes
				others = append(others, sn)
			}
		case sn.vml != "" || len(sn.otherVML) > 0:
			if sn.vml != "" {
				sn.otherVML[sn.vmlID] = sn.vml
				sn.vml = ""
			}
			others = append(others, sn)
		}
	}
	// Already as excelize expects them?
	ok := true
	for i, sn := range withNotes {
		n := strconv.Itoa(i + 1)
		ok = ok && sn.comments == "xl/comments"+n+".xml" && sn.vml == "xl/drawings/vmlDrawing"+n+".vml" && sn.commentsRelative && sn.vmlRelative
		taken[sn.comments], taken[sn.vml] = true, true
	}
	for _, sn := range others {
		for _, v := range sn.otherVML {
			taken[v] = true
		}
	}
	free := len(withNotes) + len(sheets)
	for _, zf := range zr.File {
		if m := partNumber.FindStringSubmatch(zf.Name); m != nil {
			n, _ := strconv.Atoi(m[1])
			if !taken[zf.Name] && n <= free || n <= free && n > len(withNotes) {
				ok = false // in the way of the parts of new notes
			}
		}
	}
	if ok {
		return plan, true
	}
	exists := map[string]bool{}
	for _, zf := range zr.File {
		exists[zf.Name] = true
	}
	move := func(from, to string) {
		if from == to {
			return
		}
		plan.rename[from] = to
		rels := path.Join(path.Dir(from), "_rels", path.Base(from)+".rels")
		if exists[rels] {
			plan.rename[rels] = path.Join(path.Dir(to), "_rels", path.Base(to)+".rels")
		}
	}
	retargetIn := func(sn *sheetNotes, id, target string) {
		if plan.targets[sn.rels] == nil {
			plan.targets[sn.rels] = map[string]string{}
		}
		plan.targets[sn.rels][id] = target
	}
	for i, sn := range withNotes {
		n := strconv.Itoa(i + 1)
		move(sn.comments, "xl/comments"+n+".xml")
		move(sn.vml, "xl/drawings/vmlDrawing"+n+".vml")
		retargetIn(sn, sn.commentsID, "../comments"+n+".xml")
		retargetIn(sn, sn.vmlID, "../drawings/vmlDrawing"+n+".vml")
	}
	next := max(farNumbers, free+1)
	for _, sn := range others {
		ids := make([]string, 0, len(sn.otherVML))
		for id := range sn.otherVML {
			ids = append(ids, id)
		}
		sort.Strings(ids)
		for _, id := range ids {
			n := strconv.Itoa(next)
			next++
			move(sn.otherVML[id], "xl/drawings/vmlDrawing"+n+".vml")
			retargetIn(sn, id, "../drawings/vmlDrawing"+n+".vml")
		}
	}
	// Notes parts that no sheet uses, out of the way too.
	for _, zf := range zr.File {
		if m := partNumber.FindStringSubmatch(zf.Name); m != nil && !taken[zf.Name] {
			if n, _ := strconv.Atoi(m[1]); n <= free {
				move(zf.Name, strings.Replace(zf.Name, m[1]+".", strconv.Itoa(next)+".", 1))
				next++
			}
		}
	}
	return plan, false
}

// retarget sets the targets of relationships by id.
func retarget(b []byte, targets map[string]string) []byte {
	return relElem.ReplaceAllFunc(b, func(el []byte) []byte {
		id := ""
		for _, a := range relAttr.FindAllSubmatch(el, -1) {
			if string(a[1]) == "Id" {
				id = string(a[2])
			}
		}
		t, ok := targets[id]
		if !ok {
			return el
		}
		return regexp.MustCompile(`\bTarget="[^"]*"`).ReplaceAll(el, []byte(fmt.Sprintf(`Target="%s"`, t)))
	})
}

// natural orders part names with their numbers as numbers: sheet2 before
// sheet10.
func natural(a, b string) bool {
	na, nb := trailingNumber(a), trailingNumber(b)
	if na >= 0 && nb >= 0 && strings.TrimRight(strings.TrimSuffix(a, path.Ext(a)), "0123456789") == strings.TrimRight(strings.TrimSuffix(b, path.Ext(b)), "0123456789") {
		return na < nb
	}
	return a < b
}

func trailingNumber(s string) int {
	s = strings.TrimSuffix(s, path.Ext(s))
	i := len(s)
	for i > 0 && s[i-1] >= '0' && s[i-1] <= '9' {
		i--
	}
	n, err := strconv.Atoi(s[i:])
	if err != nil {
		return -1
	}
	return n
}

// VML drawings name their namespaces v, o and x in Excel's files; openpyxl
// writes ns0, ns1 and ns2, and a file may use any others. excelize drops
// them from the root when it rewrites a drawing, leaving prefixes that point
// nowhere, and both editors look for shapes, and write them, by Excel's. So
// drawings are renamed to Excel's prefixes before either edits them.
var vmlNamespaces = map[string]string{
	"urn:schemas-microsoft-com:vml":           "v",
	"urn:schemas-microsoft-com:office:office": "o",
	"urn:schemas-microsoft-com:office:excel":  "x",
}

var vmlOrder = []string{"urn:schemas-microsoft-com:vml", "urn:schemas-microsoft-com:office:office", "urn:schemas-microsoft-com:office:excel"}

// vmlTag is a tag of a drawing: its name and attributes, as offsets.
// Drawings are not always XML (Excel leaves <br> open in a note's text), so
// they are read tag by tag.
type vmlTag struct {
	start, end int // from < to past >
	nameEnd    int // the name starts at start+1, or +2 in a closing tag
	closing    bool
	empty      bool // <a/>
	attrs      []vmlAttr
}

type vmlAttr struct{ start, nameEnd, valueStart, valueEnd, end int }

func (t vmlTag) name(b []byte) string {
	if t.closing {
		return string(b[t.start+2 : t.nameEnd])
	}
	return string(b[t.start+1 : t.nameEnd])
}

// declares tells which prefix an attribute binds ("" for the default
// namespace), and to what.
func (a vmlAttr) declares(b []byte) (prefix, ns string, ok bool) {
	name := string(b[a.start:a.nameEnd])
	if name != "xmlns" && !strings.HasPrefix(name, "xmlns:") {
		return "", "", false
	}
	return strings.TrimPrefix(strings.TrimPrefix(name, "xmlns"), ":"), html.UnescapeString(string(b[a.valueStart:a.valueEnd])), true
}

// vmlTags lists a drawing's tags, passing by comments and the like.
func vmlTags(b []byte) []vmlTag {
	var tags []vmlTag
	space := func(c byte) bool { return c == ' ' || c == '\t' || c == '\n' || c == '\r' }
	for i := 0; i < len(b); {
		k := bytes.IndexByte(b[i:], '<')
		if k < 0 {
			break
		}
		i += k
		skip := ""
		switch rest := b[i:]; {
		case bytes.HasPrefix(rest, []byte("<!--")):
			skip = "-->"
		case bytes.HasPrefix(rest, []byte("<![CDATA[")):
			skip = "]]>"
		case bytes.HasPrefix(rest, []byte("<?")), bytes.HasPrefix(rest, []byte("<!")):
			skip = ">"
		}
		if skip != "" {
			k := bytes.Index(b[i:], []byte(skip))
			if k < 0 {
				break
			}
			i += k + len(skip)
			continue
		}
		t := vmlTag{start: i, closing: i+1 < len(b) && b[i+1] == '/'}
		j := i + 1
		if t.closing {
			j++
		}
		for j < len(b) && !space(b[j]) && b[j] != '>' && b[j] != '/' {
			j++
		}
		t.nameEnd = j
		for j < len(b) && b[j] != '>' {
			if space(b[j]) || b[j] == '/' {
				t.empty = b[j] == '/'
				j++
				continue
			}
			t.empty = false
			a := vmlAttr{start: j}
			for j < len(b) && !space(b[j]) && b[j] != '=' && b[j] != '>' && b[j] != '/' {
				j++
			}
			a.nameEnd = j
			for j < len(b) && space(b[j]) {
				j++
			}
			if j < len(b) && b[j] == '=' {
				j++
				for j < len(b) && space(b[j]) {
					j++
				}
				if j < len(b) && (b[j] == '"' || b[j] == '\'') {
					a.valueStart = j + 1
					k := bytes.IndexByte(b[j+1:], b[j])
					if k < 0 {
						return tags
					}
					a.valueEnd = j + 1 + k
					j = a.valueEnd + 1
				} else {
					a.valueStart = j
					for j < len(b) && !space(b[j]) && b[j] != '>' {
						j++
					}
					a.valueEnd = j
				}
			}
			a.end = max(j, a.nameEnd)
			if a.end == a.start {
				j++ // a stray =
				continue
			}
			t.attrs = append(t.attrs, a)
		}
		if j >= len(b) {
			break
		}
		t.end = j + 1
		tags = append(tags, t)
		i = t.end
	}
	return tags
}

// canonicalVML renames a drawing's namespace prefixes to v, o and x,
// whatever the file declares, and wherever: another prefix, one per shape,
// a default namespace, or v, o or x for something else (which gets another
// prefix). A drawing named so already comes back as it is.
func canonicalVML(b []byte) []byte {
	tags := vmlTags(b)
	root := -1
	prefixes := map[string]bool{}
	atRoot, ok := map[string]bool{}, true
	for i, t := range tags {
		if root < 0 && !t.closing {
			root = i
		}
		for _, a := range t.attrs {
			prefix, ns, decl := a.declares(b)
			if !decl {
				continue
			}
			prefixes[prefix] = true
			want, known := vmlNamespaces[ns]
			if i == root && known {
				atRoot[want] = true
			}
			if known && (prefix != want || !atRoot[want]) || !known && (prefix == "v" || prefix == "o" || prefix == "x") {
				ok = false
			}
		}
	}
	if ok {
		return b
	}
	others := map[string]string{} // namespaces that lose v, o or x → their new prefix
	other := func(ns string) string {
		if others[ns] == "" {
			n := 1
			for prefixes["ns"+strconv.Itoa(n)] {
				n++
			}
			others[ns] = "ns" + strconv.Itoa(n)
			prefixes[others[ns]] = true
		}
		return others[ns]
	}
	taken := func(prefix string) bool { return prefix == "v" || prefix == "o" || prefix == "x" }

	type open struct {
		name  string            // as the file spells it
		bound map[string]string // prefix → namespace, in it
	}
	var stack []open
	// rename gives a name as it should be; attr tells an attribute's, which
	// the default namespace does not reach.
	rename := func(name string, bound map[string]string, attr bool) string {
		prefix, local, has := strings.Cut(name, ":")
		if !has {
			if prefix, local = "", name; attr {
				return name
			}
		}
		ns, isBound := bound[prefix]
		if !isBound {
			return name
		}
		if want := vmlNamespaces[ns]; want != "" {
			return want + ":" + local
		}
		if taken(prefix) {
			return other(ns) + ":" + local
		}
		return name
	}
	var out bytes.Buffer
	last := 0
	for i, t := range tags {
		out.Write(b[last:t.start])
		last = t.end
		name := t.name(b)
		if t.closing {
			at := len(stack) - 1
			for at >= 0 && stack[at].name != name {
				at--
			}
			if at < 0 {
				out.Write(b[t.start:t.end])
				continue
			}
			if at > 0 || name != "xml" {
				name = rename(name, stack[at].bound, false)
			}
			stack = stack[:at]
			out.WriteString("</" + name + ">")
			continue
		}
		bound := map[string]string{}
		if len(stack) > 0 {
			bound = stack[len(stack)-1].bound
		}
		cloned := false
		for _, a := range t.attrs {
			if prefix, ns, decl := a.declares(b); decl {
				if !cloned {
					bound, cloned = maps.Clone(bound), true
				}
				bound[prefix] = ns
			}
		}
		if !t.empty {
			stack = append(stack, open{name, bound})
		}
		out.WriteByte('<')
		if i == root && name == "xml" {
			out.WriteString(name)
		} else {
			out.WriteString(rename(name, bound, false))
		}
		if i == root {
			for _, ns := range vmlOrder {
				out.WriteString(` xmlns:` + vmlNamespaces[ns] + `="` + ns + `"`)
			}
		}
		for _, a := range t.attrs {
			prefix, ns, decl := a.declares(b)
			switch {
			case decl && vmlNamespaces[ns] != "":
				continue // on the root
			case decl && taken(prefix):
				out.WriteString(" xmlns:" + other(ns))
			case decl:
				out.WriteString(" " + string(b[a.start:a.nameEnd]))
			default:
				out.WriteString(" " + rename(string(b[a.start:a.nameEnd]), bound, true))
			}
			out.Write(b[a.nameEnd:a.end])
		}
		if t.empty {
			out.WriteByte('/')
		}
		out.WriteByte('>')
	}
	out.Write(b[last:])
	return out.Bytes()
}

// declareVML declares v, o and x on the root of a canonical drawing, for
// shapes about to be added that use all three.
func declareVML(b []byte) []byte {
	for _, t := range vmlTags(b) {
		if t.closing {
			continue
		}
		have := map[string]bool{}
		for _, a := range t.attrs {
			if prefix, _, ok := a.declares(b); ok {
				have[prefix] = true
			}
		}
		add := ""
		for _, ns := range vmlOrder {
			if p := vmlNamespaces[ns]; !have[p] {
				add += ` xmlns:` + p + `="` + ns + `"`
			}
		}
		return slices.Concat(b[:t.nameEnd], []byte(add), b[t.nameEnd:])
	}
	return b
}

var (
	noteShape   = regexp.MustCompile(`(?s)<v:shape\b[^>]*>.*?</v:shape>`)
	shapeRow    = regexp.MustCompile(`<x:Row>\s*(\d+)\s*</x:Row>`)
	shapeColumn = regexp.MustCompile(`<x:Column>\s*(\d+)\s*</x:Column>`)
	noteType    = regexp.MustCompile(`ObjectType="Note"`)
	idmapData   = regexp.MustCompile(`<o:idmap\b[^>]*\bdata="(\d+)`)
	shapeID     = regexp.MustCompile(`\bid="_x0000_s(\d+)"`)
	commentRef  = regexp.MustCompile(`<comment\b[^>]*\bref="([A-Z]+[0-9]+)"`)
)

const noteShapeType = `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`

// fitNoteShapes makes a drawing hold one note shape per note of its sheet:
// the shapes of notes that moved or went are removed, and notes without a
// shape get one. excelize finds a note's shape by an anchor that files
// from other tools do not have, or have otherwise, so it leaves shapes
// behind when notes move.
func fitNoteShapes(vml, comments []byte) []byte {
	want := map[[2]int]bool{} // 0-based row and column
	var order [][2]int
	for _, m := range commentRef.FindAllSubmatch(comments, -1) {
		if r, c, ok := grid.ParseCell(string(m[1])); ok {
			k := [2]int{r - 1, c - 1}
			if !want[k] {
				want[k] = true
				order = append(order, k)
			}
		}
	}
	// The last shape for a cell wins: excelize appends the newest.
	last := map[[2]int]int{}
	shapes := noteShape.FindAllIndex(vml, -1)
	for i, loc := range shapes {
		s := vml[loc[0]:loc[1]]
		if !noteType.Match(s) {
			continue
		}
		r, c := shapeRow.FindSubmatch(s), shapeColumn.FindSubmatch(s)
		if r == nil || c == nil {
			continue
		}
		rr, _ := strconv.Atoi(string(r[1]))
		cc, _ := strconv.Atoi(string(c[1]))
		last[[2]int{rr, cc}] = i
	}
	var out bytes.Buffer
	prev := 0
	have := map[[2]int]bool{}
	maxID := 0
	for _, m := range shapeID.FindAllSubmatch(vml, -1) {
		n, _ := strconv.Atoi(string(m[1]))
		maxID = max(maxID, n)
	}
	for i, loc := range shapes {
		s := vml[loc[0]:loc[1]]
		keep := true
		if noteType.Match(s) {
			r, c := shapeRow.FindSubmatch(s), shapeColumn.FindSubmatch(s)
			keep = false
			if r != nil && c != nil {
				rr, _ := strconv.Atoi(string(r[1]))
				cc, _ := strconv.Atoi(string(c[1]))
				k := [2]int{rr, cc}
				keep = want[k] && last[k] == i
				have[k] = have[k] || keep
			}
		}
		out.Write(vml[prev:loc[0]])
		if keep {
			out.Write(s)
		}
		prev = loc[1]
	}
	out.Write(vml[prev:])
	b := out.Bytes()
	var add bytes.Buffer
	base := 1
	if m := idmapData.FindSubmatch(b); m != nil {
		base, _ = strconv.Atoi(string(m[1]))
	}
	next := max(maxID+1, base*1024+1)
	for _, k := range order {
		if have[k] {
			continue
		}
		fmt.Fprintf(&add, `<v:shape id="_x0000_s%d" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:120pt;height:60pt;z-index:%d;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">`+
			`<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>`+
			`<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>`+
			`<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>%d, 15, %d, 10, %d, 15, %d, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>%d</x:Column></x:ClientData></v:shape>`,
			next, next-base*1024, k[1]+1, max(k[0]-1, 0), k[1]+3, k[0]+3, k[0], k[1])
		next++
	}
	if add.Len() == 0 {
		return b
	}
	b = declareVML(b)
	if !bytes.Contains(b, []byte(`id="_x0000_t202"`)) {
		add.Reset()
		return fitNoteShapes(insertShapeType(b), comments)
	}
	end := bytes.LastIndex(b, []byte("</xml>"))
	if end < 0 {
		return b
	}
	return append(append(append([]byte{}, b[:end]...), add.Bytes()...), b[end:]...)
}

// insertShapeType adds the shape type notes use to a drawing.
func insertShapeType(b []byte) []byte {
	at := bytes.Index(b, []byte("</o:shapelayout>"))
	if at >= 0 {
		at += len("</o:shapelayout>")
	} else if at = bytes.Index(b, []byte(">")); at >= 0 && bytes.HasPrefix(bytes.TrimSpace(b), []byte("<xml")) {
		at++
	} else {
		return append(b, noteShapeType...) // not a drawing we know; leave it be
	}
	return append(append(append([]byte{}, b[:at]...), noteShapeType...), b[at:]...)
}
