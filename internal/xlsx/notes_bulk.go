package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// Carry both halves of the note as written. GetComments and AddComment
// round-trip neither all rich text nor the drawing. A held note can go
// down more than once, even over its source, so its bytes are immutable.
type heldNote struct {
	Cell      string
	author    string
	text, box []byte
	source    *noteIndex
}

// One pass over each list, not a search of the drawing and all authors
// for each cell. An empty Cell is a gap closed once, at finishNotes.
type noteIndex struct {
	at            map[string]int
	threads       map[[2]int]bool
	list          []heldNote
	part, drawing string
	comments, vml []byte
	listTag       []byte
	authors       map[string]int
	names         []string
	reserved      string // comments number allocated only to make a missing drawing
	changed       bool
}

func (e *Editor) noteParts(sheet string) (part, drawing string, err error) {
	name, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return "", "", err
	}
	id := ""
	if legacy := ws.FieldByName("LegacyDrawing"); legacy.IsValid() && !legacy.IsNil() {
		id = legacy.Elem().FieldByName("RID").String()
	}
	for _, rel := range e.partRels(name) {
		if rel.ID == id && strings.HasSuffix(rel.Type, "/vmlDrawing") {
			drawing = rel.Target
		}
		if rel.Type == excelize.SourceRelationshipComments {
			part = rel.Target
		}
	}
	return part, drawing, nil
}

func (e *Editor) indexNotes(sheet string) (*noteIndex, error) {
	if n := e.f.notes[sheet]; n != nil {
		return n, nil
	}
	n := &noteIndex{at: map[string]int{}, threads: map[[2]int]bool{}, authors: map[string]int{}}
	if s := e.wb.Sheet(sheet); s != nil {
		for _, c := range s.Notes {
			if c.Thread {
				n.threads[[2]int{c.Row, c.Col}] = true
			}
		}
	}
	var err error
	n.part, n.drawing, err = e.noteParts(sheet)
	if err != nil {
		return nil, err
	}
	load := func(name string) []byte {
		v, _ := e.f.beside().Pkg.Load(name)
		b, _ := v.([]byte)
		return b
	}
	if n.part != "" {
		n.comments = load(n.part)
		if err := n.read(); err != nil {
			return nil, fmt.Errorf("cannot keep the notes on %s: %w; edit them in Excel", grid.QuoteSheet(sheet), err)
		}
	}
	if n.drawing != "" {
		n.vml = noteShape.ReplaceAllFunc(load(n.drawing), func(sh []byte) []byte {
			if !noteType.Match(sh) {
				return sh
			}
			if r, c, ok := boxCell(sh); ok {
				if i, ok := n.at[grid.CellName(r, c)]; ok {
					n.list[i].box = sh
				}
			}
			return nil
		})
	}
	if e.f.notes == nil {
		e.f.notes = map[string]*noteIndex{}
	}
	e.f.notes[sheet] = n
	return n, nil
}

// Keep the comments part's root (extension namespaces in particular)
// and rich runs; only the two lists, refs and author numbers change.
var (
	commentEl   = element("comment")
	authorList  = element("authors")
	commentList = element("commentList")
)

func (n *noteIndex) read() error {
	var start, depth int
	var cell string
	var author int
	bad := false
	err := walkSaved(n.comments, func(x *scanner, from, to int) {
		switch x.kind {
		case startToken:
			depth++
			if depth == 2 && string(x.name) == "commentList" {
				n.listTag = n.comments[from:to]
			}
			if depth != 3 {
				return
			}
			start = from
			if string(x.name) == "comment" {
				cell = string(x.attr("ref"))
				author, _ = strconv.Atoi(string(x.attr("authorId")))
			}
		case endToken:
			depth--
			if depth != 2 {
				return
			}
			switch string(x.name) {
			case "author":
				var name string
				if xml.Unmarshal(n.comments[start:to], &name) != nil {
					bad = true
					return
				}
				if _, ok := n.authors[name]; !ok {
					n.authors[name] = len(n.names)
				}
				n.names = append(n.names, name)
			case "comment":
				r, c, ok := grid.ParseCell(cell)
				if !ok || author < 0 || author >= len(n.names) {
					bad = true
					return
				}
				cell = grid.CellName(r, c)
				if _, ok := n.at[cell]; ok {
					bad = true
					return
				}
				n.at[cell] = len(n.list)
				n.list = append(n.list, heldNote{Cell: cell, author: n.names[author], text: n.comments[start:to], source: n})
			}
		}
	})
	if err != nil {
		return err
	}
	if bad || !commentList.Match(n.comments) || !authorList.Match(n.comments) {
		return fmt.Errorf("unrecognized note or author list")
	}
	return nil
}

func (e *Editor) comments(sheet string) ([]heldNote, error) {
	n, err := e.indexNotes(sheet)
	if err != nil {
		return nil, err
	}
	cs := make([]heldNote, 0, len(n.at))
	for _, c := range n.list {
		if c.Cell != "" {
			cs = append(cs, c)
		}
	}
	return cs, nil
}

func (e *Editor) deleteNote(sheet, cell string) (bool, error) {
	n, err := e.indexNotes(sheet)
	if err != nil {
		return false, err
	}
	i, ok := n.at[cell]
	if ok {
		delete(n.at, cell)
		n.list[i].Cell = ""
		n.changed = true
		e.patches.notesChanged[sheet] = true
	}
	return ok, nil
}

// Only ask excelize to make a new note, or the first pair of parts and
// their relationships. Give it empty lists: it must never decode, remove
// or serialize another shape (including a form control) along the way.
func (e *Editor) makeNote(sheet string, n *noteIndex, c excelize.Comment) (heldNote, error) {
	if n.part != "" {
		e.f.beside().Comments[n.part] = emptyPart(e.f.beside().Comments[n.part])
	}
	if n.drawing != "" {
		e.f.beside().VMLDrawing[n.drawing] = emptyPart(e.f.beside().VMLDrawing[n.drawing])
	}
	if err := e.f.AddComment(sheet, c); err != nil {
		return heldNote{}, err
	}
	if n.part == "" || n.drawing == "" {
		part, drawing, err := e.noteParts(sheet)
		if err != nil {
			return heldNote{}, err
		}
		n.part, n.drawing = part, drawing
	}
	// A producer can supply the comments alone. In that case AddComment
	// allocates a new drawing and puts the note under the drawing's
	// number, leaving the original comments relationship in place.
	generated := n.part
	if m := partNumber.FindStringSubmatch(n.drawing); m != nil {
		generated = "xl/comments" + m[1] + ".xml"
	}
	p, d := e.f.beside().Comments[generated], e.f.beside().VMLDrawing[n.drawing]
	if p == nil || d == nil || len(p.CommentList.Comment) != 1 || len(d.Shape) != 1 {
		return heldNote{}, fmt.Errorf("cannot attach a note to %s!%s; add it in Excel", grid.QuoteSheet(sheet), c.Cell)
	}
	body, err := xml.Marshal(p)
	if err != nil {
		return heldNote{}, err
	}
	if n.comments == nil {
		n.comments = append([]byte(xml.Header), body...)
		// Reserve the part now: excelize numbers the next sheet's
		// notes by how many it sees in the package.
		e.f.beside().Pkg.Store(n.part, n.comments)
	}
	box, err := xml.Marshal(d.Shape[0])
	if err != nil {
		return heldNote{}, err
	}
	if n.vml == nil {
		d.Shape = nil
		n.vml, err = xml.Marshal(d)
		if err != nil {
			return heldNote{}, err
		}
		e.f.beside().Pkg.Store(n.drawing, n.vml)
	}
	if generated != n.part {
		// Reserve that number until all sheets have their drawings.
		n.reserved = generated
		e.f.beside().Pkg.Store(generated, []byte(nil))
	}
	delete(e.f.beside().Comments, generated)
	delete(e.f.beside().Comments, n.part)
	delete(e.f.beside().VMLDrawing, n.drawing)
	return heldNote{Cell: c.Cell, author: p.Authors.Author[p.CommentList.Comment[0].AuthorID], text: commentEl.Find(body), box: box, source: n}, nil
}

func emptyPart[T any](*T) *T { return new(T) }

func (e *Editor) addNote(sheet string, c excelize.Comment) error {
	n, err := e.indexNotes(sheet)
	if err != nil {
		return err
	}
	made, err := e.makeNote(sheet, n, c)
	if err != nil {
		return err
	}
	return e.addHeldNote(sheet, c.Cell, made)
}

func (e *Editor) addHeldNote(sheet, cell string, c heldNote) error {
	if _, err := e.deleteNote(sheet, cell); err != nil {
		return err
	}
	n := e.f.notes[sheet]
	if n.part == "" || n.drawing == "" && len(c.box) > 0 {
		if _, err := e.makeNote(sheet, n, excelize.Comment{Cell: cell, Text: "note"}); err != nil {
			return err
		}
	}
	if c.source != n {
		if len(c.box) > 0 && n.drawing == "" {
			return fmt.Errorf("the note on %s has a box but %s has no drawing for notes; copy values only or move it in Excel", c.Cell, grid.QuoteSheet(sheet))
		}
		if boxRel.Match(c.box) || customBoxType(c.box) {
			return fmt.Errorf("the note on %s uses a picture or custom shape that cannot follow to %s; copy values only or move it in Excel", c.Cell, grid.QuoteSheet(sheet))
		}
		c.text = withInheritedNamespaces(c.text, n.comments, c.source.listTag, c.source.comments)
		c.box = withInheritedNamespaces(c.box, n.vml, c.source.vml)
		c.source = n
	}
	if _, ok := n.authors[c.author]; !ok {
		n.authors[c.author] = len(n.names)
		n.names = append(n.names, c.author)
	}
	n.at[cell] = len(n.list)
	c.Cell = cell
	n.list = append(n.list, c)
	n.changed = true
	e.patches.notesChanged[sheet] = true
	return nil
}

var boxRel = regexp.MustCompile(`\s(?:\w+:id|o:relid)\s*=`)

func customBoxType(sh []byte) bool {
	for _, a := range settingsIn(openTag.Find(sh)) {
		if a.name == "type" {
			return a.value != "#_x0000_t202"
		}
	}
	return false
}

// Namespaces declared above an element belong to the source part.
// Carry any that the destination lacks, nearest declarations first.
func withInheritedNamespaces(el, to []byte, from ...[]byte) []byte {
	if len(el) == 0 {
		return el
	}
	var add []byte
	root, head := startOf(to), startOf(el)
	seen := map[string]bool{}
	for _, m := range nsDeclared.FindAllSubmatch(head, -1) {
		seen[string(m[1])] = true
	}
	for _, src := range from {
		for _, m := range nsDeclared.FindAllSubmatch(startOf(src), -1) {
			key := string(m[1])
			if !seen[key] && !bytes.Contains(root, m[0]) {
				add = append(add, m[0]...)
			}
			seen[key] = true
		}
	}
	if len(add) == 0 {
		return el
	}
	if tags := vmlTags(head); len(tags) > 0 {
		at := tags[0].nameEnd
		return slices.Concat(el[:at], add, el[at:])
	}
	return el
}

// Only change the values of these attributes, whatever the quotes or
// whitespace used by the producer.
func noteAttr(el []byte, name, value string) []byte {
	tag := openTag.Find(el)
	for _, t := range vmlTags(tag) {
		for _, a := range t.attrs {
			if string(tag[a.start:a.nameEnd]) == name {
				if string(tag[a.valueStart:a.valueEnd]) == value {
					return el
				}
				return slices.Concat(el[:a.valueStart], []byte(value), el[a.valueEnd:])
			}
		}
		return slices.Concat(el[:t.nameEnd], []byte(" "+name+"=\""+value+"\""), el[t.nameEnd:])
	}
	return el
}

func (e *Editor) finishNotes() {
	for _, n := range e.f.notes {
		if n.reserved != "" {
			e.f.beside().Pkg.Delete(n.reserved)
			for i, override := range e.f.beside().ContentTypes.Overrides {
				if override.PartName == "/"+n.reserved {
					e.f.beside().ContentTypes.Overrides = slices.Delete(e.f.beside().ContentTypes.Overrides, i, i+1)
					break
				}
			}
		}
		if !n.changed {
			continue
		}
		var authors, notes, boxes bytes.Buffer
		// With a prefixed root, the new lists and any new plain notes
		// still have to be in the spreadsheet namespace.
		ns := ""
		if !bytes.Contains(startOf(n.comments), []byte(`xmlns="`+mainNS+`"`)) {
			ns = ` xmlns="` + mainNS + `"`
		}
		authors.WriteString("<authors" + ns + ">")
		for _, name := range n.names {
			authors.WriteString("<author>")
			authors.Write(xmlEscape(name))
			authors.WriteString("</author>")
		}
		authors.WriteString("</authors>")
		notes.WriteString("<commentList" + ns)
		for _, m := range nsDeclared.FindAllSubmatch(n.listTag, -1) {
			if len(m[1]) != 0 {
				notes.Write(m[0])
			}
		}
		notes.WriteByte('>')
		for _, c := range n.list {
			work.Poll()
			if c.Cell == "" {
				continue
			}
			el := noteAttr(c.text, "ref", c.Cell)
			notes.Write(noteAttr(el, "authorId", strconv.Itoa(n.authors[c.author])))
			r, col, _ := grid.ParseCell(c.Cell)
			boxes.Write(placeBox(c.box, r, col))
		}
		notes.WriteString("</commentList>")
		b := authorList.ReplaceAllLiteral(n.comments, authors.Bytes())
		e.f.beside().Pkg.Store(n.part, commentList.ReplaceAllLiteral(b, notes.Bytes()))
		if n.drawing != "" {
			e.f.beside().Pkg.Store(n.drawing, appendBoxes(n.vml, boxes.Bytes()))
		}
	}
	e.f.notes = nil
}
