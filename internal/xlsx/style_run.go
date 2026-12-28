package xlsx

import (
	"fmt"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// StyleRun indexes the records for a batch of bounded edits. Commands that move
// records or read a saved version end the batch's use of this editor.
type StyleRun struct {
	seq        int
	valid      map[string]map[cellKey]bool
	cells      map[cellKey][]Record
	last       string
	priorities map[string]int
	ids        map[string]bool
	nextID     int
}

func runEditor(editor any, sheet string) (*Editor, error) {
	var e *Editor
	switch v := editor.(type) {
	case *Editor:
		e = v
	case *Auto:
		var err error
		e, err = v.full()
		if err != nil {
			return nil, err
		}
		e.ready(sheet)
	}
	if e == nil {
		return nil, fmt.Errorf("styling needs a workbook")
	}
	return e, nil
}

// Validate avoids cutting every earlier rule out of each new range.
// The index is conservative. Large areas and overlaps keep the ordinary
// check, even when a rule covering the cell has since been replaced.
func (s *StyleRun) Validate(editor any, sheet string, at grid.Range, rule ValidationRule) (string, error) {
	e, err := runEditor(editor, sheet)
	if err != nil {
		return "", err
	}
	if s.valid == nil {
		s.valid = map[string]map[cellKey]bool{}
	}
	seen, known := s.valid[sheet]
	if !known {
		if err := e.plainValidations(sheet); err != nil {
			return "", err
		}
		dvs, err := e.validationsNow(sheet)
		if err != nil {
			return "", err
		}
		seen = map[cellKey]bool{}
		for _, dv := range dvs {
			ranges := sqrefRanges(dv.Sqref)
			if len(ranges) == 0 {
				seen = nil
				break
			}
			for _, r := range ranges {
				if r.Rows()*r.Cols() > 65536 || len(seen) > 65536 {
					seen = nil
					break
				}
				markValidation(seen, sheet, r)
			}
			if seen == nil {
				break
			}
		}
		s.valid[sheet] = seen
	}
	if seen == nil || at.Rows()*at.Cols() > 65536 {
		s.valid[sheet] = nil
		return e.Validate(sheet, at, rule)
	}
	return e.validate(sheet, at, rule, markValidation(seen, sheet, at))
}

func markValidation(seen map[cellKey]bool, sheet string, at grid.Range) bool {
	clear := false
	for row := at.R1; row <= at.R2; row++ {
		for col := at.C1; col <= at.C2; col++ {
			k := keyOf(sheet, row, col)
			clear = clear || seen[k]
			seen[k] = true
		}
	}
	return clear
}

func (s *StyleRun) Apply(editor any, sheet string, at grid.Range, l *Look) (StyleResult, error) {
	e, err := runEditor(editor, sheet)
	if err != nil {
		return StyleResult{}, err
	}
	// Notes about an automatic choice of colour are per command.
	if e.st != nil {
		clear(e.st.notes)
		e.st.order = nil
	}
	e.run = s
	return e.style(sheet, at, l, s.addRunRecord)
}

func recordStart(r Record) cellKey {
	at := r.Range()
	return keyOf(r.Sheet, at.R1, at.C1)
}

func (s *StyleRun) loadRunRecords(f *excelize.File) error {
	if s.cells != nil {
		return nil
	}
	s.cells = map[cellKey][]Record{}
	recs, gone := readRecords(f)
	if err := dropRecords(f, gone...); err != nil {
		return err
	}
	for _, old := range recs {
		s.seq = max(s.seq, old.Seq)
		if old.Kind == "style" || old.Kind == "cond" {
			k := recordStart(old)
			s.cells[k] = append(s.cells[k], old)
		}
	}
	return nil
}

func (s *StyleRun) Cond(editor any, sheet string, at grid.Range, ws []string) (string, error) {
	e, err := runEditor(editor, sheet)
	if err != nil {
		return "", err
	}
	if err := s.loadRunRecords(e.f.beside()); err != nil {
		return "", err
	}
	e.run = s
	return e.Cond(sheet, at, ws)
}

func (s *StyleRun) addRunRecord(f *excelize.File, r Record) (bool, error) {
	if r.tooLong() != "" {
		return false, nil
	}
	if err := s.loadRunRecords(f); err != nil {
		return false, err
	}
	for _, last := range s.cells[recordStart(r)] {
		if last.Seq == s.seq && r.repeats(last) {
			return true, nil
		}
	}
	// A style can supersede only records whose first area starts in it.
	// Walk the smaller of the target rectangle and the index.
	if r.Kind == "style" {
		remove := func(k cellKey) error {
			if len(s.cells[k]) == 0 {
				return nil
			}
			keep := s.cells[k][:0]
			for _, old := range s.cells[k] {
				if supersedes(r, old) {
					if err := dropRecords(f, old.name); err != nil {
						return err
					}
				} else {
					keep = append(keep, old)
				}
			}
			s.cells[k] = keep
			return nil
		}
		at := r.Range()
		if at.Rows()*at.Cols() > len(s.cells) {
			for k := range s.cells {
				if err := remove(k); err != nil {
					return false, err
				}
			}
		} else {
			for row := at.R1; row <= at.R2; row++ {
				for col := at.C1; col <= at.C2; col++ {
					if err := remove(keyOf(r.Sheet, row, col)); err != nil {
						return false, err
					}
				}
			}
		}
	}
	k := recordStart(r)
	s.seq++
	r.Seq = s.seq
	r.name = fmt.Sprintf("%s%06d", recordPrefix, s.seq)
	s.cells[k] = append(s.cells[k], r)
	// Each new name is above every sequence seen, so there is no
	// duplicate to look for. Ask excelize to validate and make the name
	// against an empty list, then append it to the others. An earlier save
	// would already have marked the preceding record as hidden.
	if s.last == "" || f.WorkBook.DefinedNames == nil {
		s.last = r.name
		return true, f.SetDefinedName(r.definedName())
	}
	names := f.WorkBook.DefinedNames
	old := names.DefinedName
	if n := len(old); n > 0 && old[n-1].Name == s.last {
		old[n-1].Hidden = true
	}
	names.DefinedName = nil
	err := f.SetDefinedName(r.definedName())
	names.DefinedName = append(old, names.DefinedName...)
	s.last = r.name
	return true, err
}
