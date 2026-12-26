package xlsx

import (
	"encoding/xml"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// A sheet has two lists in file order: notes and the shapes of their boxes.
// Removing one through excelize reads every box up to it (including decoding
// the XML inside each), and adding one searches all notes and authors. Keep
// the lists in order, indexing both, and close the gaps once, before a read
// or write. The first change still goes through excelize as usual: it loads
// or makes the parts and their relationships.
type noteIndex struct {
	at            map[string]int
	threads       map[[2]int]bool
	part, drawing string
	authors       map[string]int
	gone, boxes   map[int]bool
	anchors       map[[2]int][]int
	scanned       int
}

func (e *Editor) indexNotes(sheet string) (*noteIndex, error) {
	if n := e.f.notes[sheet]; n != nil {
		return n, nil
	}
	cs, err := e.f.beside().GetComments(sheet)
	if err != nil {
		return nil, err
	}
	n := &noteIndex{at: map[string]int{}, threads: map[[2]int]bool{}}
	for i, c := range cs {
		n.at[c.Cell] = i
	}
	if s := e.wb.Sheet(sheet); s != nil {
		for _, c := range s.Notes {
			if c.Thread {
				n.threads[[2]int{c.Row, c.Col}] = true
			}
		}
	}
	if e.f.notes == nil {
		e.f.notes = map[string]*noteIndex{}
	}
	e.f.notes[sheet] = n
	return n, nil
}

// normalizeNotes pairs each comments part with the like-numbered drawing.
// For an unusual package we cannot match, keep using the single-note calls.
func (e *Editor) changedNotes(sheet string) {
	delete(e.f.notes, sheet)
	part, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return
	}
	legacy := ws.FieldByName("LegacyDrawing")
	if !legacy.IsValid() || legacy.IsNil() {
		return
	}
	id := legacy.Elem().FieldByName("RID").String()
	rels := e.partRels(part)
	drawing := ""
	for _, rel := range rels {
		if rel.ID == id {
			drawing = rel.Target
		}
	}
	for _, rel := range rels {
		if rel.Type != excelize.SourceRelationshipComments {
			continue
		}
		p := e.f.beside().Comments[rel.Target]
		m := partNumber.FindStringSubmatch(rel.Target)
		if p == nil || m == nil {
			return
		}
		if drawing != "xl/drawings/vmlDrawing"+m[1]+".vml" || e.f.beside().VMLDrawing[drawing] == nil {
			return
		}
		n, err := e.indexNotes(sheet)
		if err != nil || len(n.at) != len(p.CommentList.Comment) {
			return
		}
		n.part, n.drawing = rel.Target, drawing
		n.authors = map[string]int{}
		for i, a := range p.Authors.Author {
			if _, ok := n.authors[a]; !ok {
				n.authors[a] = i
			}
		}
		n.gone, n.boxes = map[int]bool{}, map[int]bool{}
		n.anchors = map[[2]int][]int{}
		return
	}
}

func (e *Editor) deleteNote(sheet, cell string) (bool, error) {
	n, err := e.indexNotes(sheet)
	if err != nil {
		return false, err
	}
	i, had := n.at[cell]
	if !had {
		return false, nil
	}
	e.patches.notesChanged[sheet] = true
	if n.part == "" {
		if err := e.f.beside().DeleteComment(sheet, cell); err != nil {
			return true, err
		}
		e.changedNotes(sheet)
		return true, nil
	}
	delete(n.at, cell)
	n.gone[i] = true
	// Like DeleteComment, remove only the first shape anchored here. In
	// foreign drawings that need not be the note's own cell. fitNoteShapes
	// reconciles remaining shapes and notes at save.
	col, row, err := excelize.CellNameToCoordinates(cell)
	if err != nil {
		return true, err
	}
	at := [2]int{col - 1, row - 1}
	shapes := e.f.beside().VMLDrawing[n.drawing].Shape
	for len(n.anchors[at]) == 0 && n.scanned < len(shapes) {
		work.Poll()
		k := n.scanned
		pos, ok, err := noteAnchor(shapes[k].Val)
		if err != nil {
			return true, err
		}
		if ok {
			n.anchors[pos] = append(n.anchors[pos], k)
		}
		n.scanned++
	}
	if a := n.anchors[at]; len(a) > 0 {
		n.boxes[a[0]] = true
		n.anchors[at] = a[1:]
	}
	return true, nil
}

func noteAnchor(body string) ([2]int, bool, error) {
	var s struct {
		Data struct {
			Kind   string `xml:"ObjectType,attr"`
			Anchor string `xml:"Anchor"`
		} `xml:"ClientData"`
	}
	var pos [2]int
	if xml.Unmarshal([]byte("<shape>"+body+"</shape>"), &s) != nil || s.Data.Kind != "Note" || s.Data.Anchor == "" {
		return pos, false, nil
	}
	a := strings.Split(s.Data.Anchor, ",")
	if len(a) != 8 {
		return pos, false, excelize.ErrParameterInvalid
	}
	col, err := strconv.Atoi(strings.TrimSpace(a[0]))
	if err != nil {
		return pos, false, excelize.ErrColumnNumber
	}
	row, err := strconv.Atoi(strings.TrimSpace(a[2]))
	return [2]int{col, row}, true, err
}

// Give AddComment an empty comments part to write into. It still sets the
// box from the actual row heights and column widths and encodes rich text,
// default fonts, UTF-16 limits and the author exactly as for a single note.
func (e *Editor) addNote(sheet string, c excelize.Comment) error {
	e.patches.notesChanged[sheet] = true
	n := e.f.notes[sheet]
	if n == nil || n.part == "" {
		if err := e.f.AddComment(sheet, c); err != nil {
			return err
		}
		e.changedNotes(sheet)
		return nil
	}
	parts := e.f.beside().Comments
	p := parts[n.part]
	parts[n.part] = emptyPart(p)
	defer func() { parts[n.part] = p }()
	if err := e.f.AddComment(sheet, c); err != nil {
		return err
	}
	made := parts[n.part]
	comment := made.CommentList.Comment[0]
	author := made.Authors.Author[comment.AuthorID]
	id, ok := n.authors[author]
	if !ok {
		id = len(p.Authors.Author)
		p.Authors.Author = append(p.Authors.Author, author)
		n.authors[author] = id
	}
	comment.AuthorID = id
	n.at[c.Cell] = len(p.CommentList.Comment)
	p.CommentList.Comment = append(p.CommentList.Comment, comment)
	return nil
}

func emptyPart[T any](*T) *T { return new(T) }

func (e *Editor) finishNotes() {
	for _, n := range e.f.notes {
		if n.part == "" {
			continue
		}
		parts := e.f.beside().Comments
		p := parts[n.part]
		// Start fresh so excelize rebuilds its own private cell index.
		next := emptyPart(p)
		next.XMLName, next.Authors = p.XMLName, p.Authors
		next.CommentList.Comment = withoutNotes(p.CommentList.Comment, n.gone)
		parts[n.part] = next
		d := e.f.beside().VMLDrawing[n.drawing]
		d.Shape = withoutNotes(d.Shape, n.boxes)
	}
	e.f.notes = nil
}

func withoutNotes[T any](all []T, gone map[int]bool) []T {
	if len(gone) == 0 {
		return all
	}
	kept := all[:0]
	for i, c := range all {
		if !gone[i] {
			kept = append(kept, c)
		}
	}
	clear(all[len(kept):])
	return kept
}

func (e *Editor) comments(sheet string) ([]excelize.Comment, error) {
	e.finishNotes()
	return e.f.beside().GetComments(sheet)
}
