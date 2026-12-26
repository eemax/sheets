package xlsx

import (
	"fmt"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// StyleRun indexes the records for a sequence of single-cell styles or validations in one
// editor. Nothing else may edit the workbook until the sequence is over.
type StyleRun struct {
	seq   int
	valid map[string]map[cellKey]bool
	cells map[cellKey][]Record
	last  string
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

// Validate avoids cutting every earlier rule out of each new cell on
// an initially unvalidated sheet. An existing or repeated target still
// needs the ordinary overlap check.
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
		if len(dvs) == 0 {
			seen = map[cellKey]bool{}
		}
		s.valid[sheet] = seen
	}
	if seen == nil || at.Rows() != 1 || at.Cols() != 1 {
		s.valid[sheet] = nil
		return e.Validate(sheet, at, rule)
	}
	k := keyOf(sheet, at.R1, at.C1)
	clear := seen[k]
	seen[k] = true
	return e.validate(sheet, at, rule, clear)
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
	return e.style(sheet, at, l, s.record)
}

func (s *StyleRun) record(f *excelize.File, r Record) (bool, error) {
	if r.tooLong() != "" {
		return false, nil
	}
	key := func(r Record) cellKey { at := r.Range(); return keyOf(r.Sheet, at.R1, at.C1) }
	if s.cells == nil {
		s.cells = map[cellKey][]Record{}
		recs, gone := readRecords(f)
		if err := dropRecords(f, gone...); err != nil {
			return false, err
		}
		for _, old := range recs {
			s.seq = max(s.seq, old.Seq)
			// A single cell can only supersede records beginning on that cell.
			if old.Kind == "style" {
				k := key(old)
				s.cells[k] = append(s.cells[k], old)
			}
		}
	}
	k := key(r)
	keep := s.cells[k][:0]
	for _, old := range s.cells[k] {
		if supersedes(r, old) {
			if err := dropRecords(f, old.name); err != nil {
				return false, err
			}
		} else {
			keep = append(keep, old)
		}
	}
	s.seq++
	r.Seq = s.seq
	r.name = fmt.Sprintf("%s%06d", recordPrefix, s.seq)
	s.cells[k] = append(keep, r)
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
