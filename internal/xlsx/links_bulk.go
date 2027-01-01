package xlsx

import (
	"fmt"
	"maps"
	"reflect"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// A paste or sort knows all the links it takes off and puts down. Doing
// that cell by cell searches every link and every relationship each time.
// Keep the last write to each cell, then walk each sheet's list once.
type linkBatch struct {
	bySheet map[string]*linkWrites
}

type linkWrites struct {
	over CellSet
	add  map[[2]int]*grid.Link
}

func (e *Editor) collectLinks(sheets ...string) *linkBatch {
	for _, sheet := range sheets {
		if s := e.wb.Sheet(sheet); s != nil && len(s.Links) > 0 {
			return &linkBatch{bySheet: map[string]*linkWrites{}}
		}
	}
	return nil
}

func (b *linkBatch) put(sheet string, row, col int, l *grid.Link) {
	w := b.bySheet[sheet]
	if w == nil {
		w = &linkWrites{add: map[[2]int]*grid.Link{}}
		b.bySheet[sheet] = w
	}
	w.over.Add(row, col)
	if l == nil {
		delete(w.add, [2]int{row, col})
	} else {
		w.add[[2]int{row, col}] = l
	}
}

func (b *linkBatch) apply(e *Editor) error {
	if b == nil {
		return nil
	}
	for _, sheet := range slices.Sorted(maps.Keys(b.bySheet)) {
		if err := e.putLinks(sheet, b.bySheet[sheet]); err != nil {
			return err
		}
	}
	return nil
}

// Retain every untouched link as written. As for a row deletion, cleanLinks
// at save discards relationships only when nobody else refers to them.
func (e *Editor) putLinks(sheet string, edits *linkWrites) error {
	part, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return err
	}
	hs := ws.FieldByName("Hyperlinks")
	if hs.IsNil() {
		hs.Set(reflect.New(hs.Type().Elem()))
	}
	links := hs.Elem().FieldByName("Hyperlink")
	kept := reflect.MakeSlice(links.Type(), 0, links.Len())
	for i := range links.Len() {
		h := links.Index(i)
		ref := h.FieldByName("Ref").String()
		r, err := grid.ParseRange(ref)
		if err != nil {
			return err
		}
		if !edits.over.Has(r.R1, r.C1) {
			kept = reflect.Append(kept, h)
		}
	}
	if err := CheckLinkCount(sheet, kept.Len()+len(edits.add)); err != nil {
		return err
	}
	// Let excelize make the relationships part and declare its namespace
	// on the first external link. Subsequent links get fresh ids in order.
	links.SetZero()
	var rels reflect.Value
	next := 0
	for _, at := range inOrder(edits.add) {
		l := edits.add[at]
		ref := grid.CellName(at[0], at[1])
		h := reflect.New(links.Type().Elem()).Elem()
		h.FieldByName("Ref").SetString(ref)
		h.FieldByName("Location").SetString(l.Location)
		h.FieldByName("Display").SetString(l.Display)
		h.FieldByName("Tooltip").SetString(l.Tooltip)
		if l.URL != "" {
			var id string
			if !rels.IsValid() {
				if err := e.f.beside().SetCellHyperLink(sheet, ref, l.URL, "External"); err != nil {
					return err
				}
				root, ok := e.f.beside().Relationships.Load(relsOf(part))
				if !ok || links.Len() != 1 {
					return fmt.Errorf("cannot keep the hyperlinks on %s; edit them in Excel", grid.QuoteSheet(sheet))
				}
				rels = reflect.ValueOf(root).Elem().FieldByName("Relationships")
				id = links.Index(0).FieldByName("RID").String()
				next, err = strconv.Atoi(strings.TrimPrefix(id, "rId"))
				if err != nil {
					return err
				}
			} else {
				next++
				id = "rId" + strconv.Itoa(next)
				rel := reflect.New(rels.Type().Elem()).Elem()
				rel.FieldByName("ID").SetString(id)
				rel.FieldByName("Type").SetString(excelize.SourceRelationshipHyperLink)
				rel.FieldByName("TargetMode").SetString("External")
				rel.FieldByName("Target").SetString(l.URL)
				rels.Set(reflect.Append(rels, rel))
			}
			h.FieldByName("RID").SetString(id)
		}
		kept = reflect.Append(kept, h)
	}
	if kept.Len() == 0 {
		hs.SetZero()
	} else {
		links.Set(kept)
	}
	return nil
}
