package xlsx

import (
	"fmt"
	"math"
	"regexp"
	"strings"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// linkColor is the colour of hyperlinks in Excel's Office theme.
const linkColor = "0563C1"

// linkLook is how a hyperlink looks: blue and underlined.
func linkLook() *Look {
	on := true
	return &Look{Color: linkColor, Underline: &on}
}

// SetNote puts a note on a cell, replacing the one there; empty text
// removes it. A comment thread (Excel 365) is left alone: sheets cannot
// write those.
func (e *Editor) SetNote(sheet string, row, col int, text, author string) error {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return err
	}
	if err := e.checkPivot(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}); err != nil {
		return err
	}
	cell := grid.CellName(row, col)
	n, err := e.indexNotes(sheet)
	if err != nil {
		return err
	}
	if n.threads[[2]int{row, col}] {
		return fmt.Errorf("%s holds a comment thread (Excel 365); sheets cannot change those: reply or delete it in Excel", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}))
	}
	had, err := e.deleteNote(sheet, cell)
	if err != nil {
		return err
	}
	if had || text != "" {
		e.give(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})
	}
	if text == "" {
		return nil
	}
	if utf8.RuneCountInString(text) > 32000 {
		return fmt.Errorf("a note holds up to 32,000 characters; this one has %d", utf8.RuneCountInString(text))
	}
	w, h := noteSize(text)
	return e.addNote(sheet, excelize.Comment{Cell: cell, Author: author, Text: text, Width: w, Height: h})
}

// noteSize is a box size, in points, that shows a note's text: about 30
// characters a line, growing up to a page.
func noteSize(text string) (w, h uint) {
	lines := 0
	for _, l := range strings.Split(text, "\n") {
		lines += max(1, int(math.Ceil(float64(utf8.RuneCountInString(l))/30)))
	}
	return 160, uint(min(max(lines*13+12, 56), 400))
}

// SetLink puts a hyperlink on a cell: to a web address, file or e-mail
// (url), or to a place in the workbook (location, like Sheet!A1). The
// cell gets text when given, or the address itself when empty, and the
// look of a link. A nil link removes the cell's hyperlink.
func (e *Editor) SetLink(sheet string, row, col int, l *grid.Link, text string) error {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return err
	}
	if err := e.checkPivot(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}); err != nil {
		return err
	}
	cell := grid.CellName(row, col)
	at := grid.Range{R1: row, C1: col, R2: row, C2: col}
	if _, err := e.linkSpans(sheet, at, grid.Range{}); err != nil {
		return err
	}
	if l == nil {
		had, _, err := e.f.beside().GetCellHyperLink(sheet, cell)
		if err != nil {
			return err
		}
		if err := e.putLink(sheet, cell, nil); err != nil {
			return err
		}
		was, err := e.f.GetCellStyle(sheet, cell)
		if err != nil {
			return err
		}
		if err := e.unlinkLook(sheet, row, col); err != nil {
			return err
		}
		if now, err := e.f.GetCellStyle(sheet, cell); had || err != nil || now != was {
			e.give(sheet, at)
		}
		return nil
	}
	cur, err := e.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	if err != nil {
		return err
	}
	if fm, _ := e.f.GetCellFormula(sheet, cell); fm != "" {
		cur = "=" + fm
	}
	if text == "" && cur == "" {
		text = strings.TrimPrefix(l.URL, "mailto:")
		if l.URL == "" {
			text = l.Location
		}
	}
	if text != "" {
		// A link's label is a cell write too: respect merges and arrays.
		if err := e.Set(sheet, row, col, input.Value{Kind: grid.Text, Text: text}); err != nil {
			return err
		}
	}
	e.give(sheet, at)
	if err := e.putLink(sheet, cell, l); err != nil {
		return err
	}
	return e.linkLook(e.styler(), sheet, row, col)
}

// linkLook gives a cell the look of a link: underlined, and blue unless
// that would be hard to read on its fill.
func (e *Editor) linkLook(st *styler, sheet string, row, col int) error {
	return lookLikeLink(st, sheet, row, col)
}

func lookLikeLink(st *styler, sheet string, row, col int) error {
	l := linkLook()
	if fill := fillOf(st.f, sheet, row, col); fill != "" && contrast(linkColor, fill) < 4.5 {
		l.Color = ""
	}
	return st.apply(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}, l, nil)
}

// unlinkLook takes the look of a link off a cell that has exactly it.
func (e *Editor) unlinkLook(sheet string, row, col int) error {
	id, err := e.f.GetCellStyle(sheet, grid.CellName(row, col))
	if err != nil {
		return err
	}
	s, err := CellStyle(e.f.beside(), id)
	if err != nil || s.Font == nil || s.Font.Underline != "single" || !strings.EqualFold(strings.TrimPrefix(s.Font.Color, "FF"), linkColor) {
		return err
	}
	off := false
	return e.styler().apply(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}, &Look{Color: "000000", Underline: &off}, nil)
}

// fillOf is a cell's solid fill colour, "" for none.
func fillOf(f *sheetFile, sheet string, row, col int) string {
	id, err := f.GetCellStyle(sheet, grid.CellName(row, col))
	if err != nil {
		return ""
	}
	s, err := CellStyle(f.beside(), id)
	if err != nil || s.Fill.Type != "pattern" || s.Fill.Pattern != 1 || len(s.Fill.Color) == 0 {
		return ""
	}
	c := strings.TrimPrefix(s.Fill.Color[0], "#")
	if len(c) == 8 {
		c = c[2:]
	}
	return strings.ToUpper(c)
}

// A note as excelize holds it, to put back elsewhere.
type heldNote struct {
	row, col int
	c        excelize.Comment
}

// moveNotes moves a sheet's notes for cells moved by move, which reports
// where a cell went and false when it went away (its row or column was
// deleted). excelize leaves notes where they were when rows or columns
// move. Comment threads (Excel 365) follow at save (see moveThreads).
func (e *Editor) moveNotes(sheet string, move func(r, c int) (int, int, bool)) error {
	e.patches.threadMoves = append(e.patches.threadMoves, threadMove{sheet: sheet, move: move})
	cs, err := e.comments(sheet)
	if err != nil || len(cs) == 0 {
		return err
	}
	var put []heldNote
	for _, c := range cs {
		r, col, ok := grid.ParseCell(c.Cell)
		if !ok {
			continue
		}
		nr, nc, keep := move(r, col)
		if keep && nr == r && nc == col {
			continue
		}
		if _, err := e.deleteNote(sheet, c.Cell); err != nil {
			return err
		}
		if keep {
			c.Cell = grid.CellName(nr, nc)
			put = append(put, heldNote{nr, nc, c})
		}
	}
	for _, n := range put {
		if err := e.addHeldNote(sheet, n); err != nil {
			return err
		}
	}
	return nil
}

// addHeldNote puts back a note excelize read, replacing one on its cell.
func (e *Editor) addHeldNote(sheet string, n heldNote) error {
	if _, err := e.deleteNote(sheet, n.c.Cell); err != nil {
		return err
	}
	c := n.c
	if len(c.Paragraph) > 0 {
		c.Text = ""
	}
	if c.Width == 0 || c.Height == 0 {
		var b strings.Builder
		b.WriteString(c.Text)
		for _, p := range c.Paragraph {
			b.WriteString(p.Text)
		}
		c.Width, c.Height = noteSize(b.String())
	}
	return e.addNote(sheet, c)
}

// threadMove is a move of cells whose comment threads follow at save.
type threadMove struct {
	sheet string
	move  func(r, c int) (int, int, bool)
}

var (
	threadRef  = regexp.MustCompile(`(<threadedComment\b[^>]*?\bref=")([A-Z]+[0-9]+)(")`)
	threadElem = regexp.MustCompile(`(?s)<threadedComment\b[^>]*?\bref="([A-Z]+[0-9]+)".*?</threadedComment>|<threadedComment\b[^>]*?\bref="([A-Z]+[0-9]+)"[^>]*/>`)
)

// moveThreads applies moves of cells to a threadedComments part: threads
// follow their cells, and go with them when deleted.
func moveThreads(b []byte, moves []threadMove) []byte {
	where := func(ref string) (string, bool) {
		r, c, ok := grid.ParseCell(ref)
		if !ok {
			return ref, true
		}
		for _, m := range moves {
			if r, c, ok = m.move(r, c); !ok {
				return "", false
			}
		}
		return grid.CellName(r, c), true
	}
	b = threadElem.ReplaceAllFunc(b, func(m []byte) []byte {
		g := threadElem.FindSubmatch(m)
		ref := string(g[1])
		if ref == "" {
			ref = string(g[2])
		}
		if _, ok := where(ref); !ok {
			return nil
		}
		return m
	})
	return threadRef.ReplaceAllFunc(b, func(m []byte) []byte {
		g := threadRef.FindSubmatch(m)
		ref, _ := where(string(g[2]))
		return append(append(append([]byte{}, g[1]...), ref...), g[3]...)
	})
}

var inlineText = regexp.MustCompile(`(?s)<is>\s*<t\b[^>]*>(.*?)</t>\s*</is>`)

// retypeErrors turns the given cells, written as inline text, into error
// values.
func retypeErrors(b []byte, cells map[string]bool) []byte {
	return rewriteCells(b, func(ref string) bool { return cells[ref] }, func(m []byte, _ string) []byte {
		head := m[:strings.IndexByte(string(m), '>')+1]
		g := inlineText.FindSubmatch(m)
		if g == nil {
			return m
		}
		head = vmAttr.ReplaceAll(typeAttr.ReplaceAll(head, nil), nil)
		out := append([]byte{}, head[:len(head)-1]...)
		out = append(out, ` t="e"><v>`...)
		out = append(out, g[1]...)
		return append(out, "</v></c>"...)
	})
}

// putLink writes the link, not the cell value or its look. A relationship
// names the file and location names a place in it. Excelize's setter takes
// either one; give the second to the link it just appended.
func (e *Editor) putLink(sheet, cell string, l *grid.Link) error {
	// Several links may share a relationship. Removing one must not delete
	// the address of the others.
	if s := e.wb.Sheet(sheet); s != nil && len(s.Links) > 1 {
		if had, _, err := e.f.beside().GetCellHyperLink(sheet, cell); err != nil {
			return err
		} else if had {
			ws, err := e.worksheet(sheet)
			if err != nil {
				return err
			}
			links := ws.FieldByName("Hyperlinks").Elem().FieldByName("Hyperlink")
			row, col, _ := grid.ParseCell(cell)
			for i := range links.Len() {
				h := links.Index(i)
				ref := h.FieldByName("Ref").String()
				if ref != cell {
					// Removing any cell in a range removes its entire link.
					if r, err := grid.ParseRange(ref); err != nil || !r.Contains(row, col) {
						continue
					}
				}
				id := h.FieldByName("RID")
				for j := range links.Len() {
					if i != j && links.Index(j).FieldByName("RID").String() == id.String() {
						id.SetZero()
						break
					}
				}
				break
			}
		}
	}
	if err := e.f.beside().SetCellHyperLink(sheet, cell, "", "None"); err != nil || l == nil {
		return err
	}
	opts := excelize.HyperlinkOpts{Tooltip: &l.Tooltip, Display: &l.Display}
	if l.URL == "" {
		return e.f.beside().SetCellHyperLink(sheet, cell, l.Location, "Location", opts)
	}
	if err := e.f.beside().SetCellHyperLink(sheet, cell, l.URL, "External", opts); err != nil || l.Location == "" {
		return err
	}
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	links := ws.FieldByName("Hyperlinks").Elem().FieldByName("Hyperlink")
	if links.Len() == 0 || links.Index(links.Len()-1).FieldByName("Ref").String() != cell {
		return fmt.Errorf("cannot keep the link to %s in %s!%s; edit it in Excel", l.Location, grid.QuoteSheet(sheet), cell)
	}
	links.Index(links.Len() - 1).FieldByName("Location").SetString(l.Location)
	return nil
}

// linkSpans finds links that have to travel whole. A move can land
// across a link leaving with the source, but not part of any other link.
func (e *Editor) linkSpans(sheet string, r, leaving grid.Range) ([]grid.Range, error) {
	var spans []grid.Range
	if s := e.wb.Sheet(sheet); s != nil {
		for _, l := range s.Links {
			if l.Span.R1 == 0 {
				continue
			}
			hit := r.Intersect(l.Span)
			if hit.Empty() || leaving.Intersect(l.Span) == l.Span {
				continue
			}
			if hit != l.Span {
				return nil, fmt.Errorf("%s cuts through the hyperlink over %s; include the whole link or edit it in Excel", grid.FormatRef(sheet, r), l.Span)
			}
			spans = append(spans, l.Span)
		}
	}
	return spans, nil
}

// putLink writes the first cell only. Restore the spans once every cell
// is in place: excelize would otherwise remove the link again as soon
// as a cell under it was cleared, even one that was about to be written.
func (e *Editor) restoreLinkSpans(sheet string, spans []grid.Range) error {
	if len(spans) == 0 {
		return nil
	}
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	at := make(map[string]grid.Range, len(spans))
	for _, span := range spans {
		at[grid.CellName(span.R1, span.C1)] = span
	}
	if hs := ws.FieldByName("Hyperlinks"); !hs.IsNil() {
		links := hs.Elem().FieldByName("Hyperlink")
		for i := range links.Len() {
			ref := links.Index(i).FieldByName("Ref")
			if span, ok := at[ref.String()]; ok {
				delete(at, ref.String())
				ref.SetString(span.String())
			}
		}
	}
	if len(at) != 0 {
		return fmt.Errorf("cannot keep all hyperlinks on %s; edit it in Excel", grid.QuoteSheet(sheet))
	}
	return nil
}
