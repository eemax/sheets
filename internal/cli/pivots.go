package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/lint"
	"github.com/eemax/sheets/internal/xlsx"
)

// A source can be written as a sheet and cells, an Excel table name,
// or a defined name. A name may itself be a calculation: not knowing
// its range is not evidence that it is missing.
type pivotInput struct {
	sheet *grid.Sheet
	cells grid.Range
	name  string
}

func pivotInputs(wb *grid.Workbook, p grid.Pivot) ([]pivotInput, string) {
	if p.Problem != "" {
		return nil, p.Problem
	}
	var out []pivotInput
	for _, src := range p.Sources {
		in, why := pivotInputOf(wb, src)
		if why != "" {
			return nil, why
		}
		out = append(out, in)
	}
	return out, ""
}

func pivotInputOf(wb *grid.Workbook, src grid.PivotSource) (pivotInput, string) {
	var in pivotInput
	if src.Name != "" {
		for _, s := range wb.Sheets {
			for _, t := range s.Tables {
				if strings.EqualFold(t.Name, src.Name) {
					return pivotInput{s, t.Range, t.Name}, ""
				}
			}
		}
		ref, ok := wb.Defined(src.Sheet)(src.Name)
		if !ok {
			return in, fmt.Sprintf("is missing its source table or name %q", src.Name)
		}
		if strings.HasPrefix(ref, "#REF!") || strings.HasSuffix(ref, "!#REF!") {
			return in, fmt.Sprintf("has a broken source %s (%s)", src.Name, ref)
		}
		at, err := grid.ParseRef(ref, nil)
		if err != nil || at.Range == nil || strings.HasPrefix(at.Sheet, "[") {
			return pivotInput{name: src.Name + "=" + ref}, ""
		}
		if at.Sheet != "" {
			src.Sheet = at.Sheet
		}
		if src.Sheet == "" {
			return pivotInput{name: src.Name + "=" + ref}, ""
		}
		src.Ref = at.Range.String()
	}
	if src.Sheet == "" {
		return in, "has no worksheet source"
	}
	s := wb.Sheet(src.Sheet)
	if s == nil {
		return in, fmt.Sprintf("is missing its source sheet %q", src.Sheet)
	}
	r, err := grid.ParseRange(src.Ref)
	if err != nil {
		return in, fmt.Sprintf("has no usable source range on %s", grid.QuoteSheet(s.Name))
	}
	if !src.Consolidation {
		// Removing the source's rows can leave a well-formed reference
		// where there is no longer even a header.
		header := r
		header.R2 = r.R1
		has := false
		s.Each(header, func(_, _ int, _ *grid.Cell) { has = true })
		if !has {
			return in, "has no source headings at " + grid.FormatRef(s.Name, header)
		}
	}
	return pivotInput{s, r, grid.FormatRef(s.Name, r)}, ""
}

func pivotFindings(wb *grid.Workbook) (out []checkFinding) {
	owners := map[string]string{}
	for _, s := range wb.Sheets {
		for _, p := range s.Pivots {
			part := strings.ToLower(p.Part)
			_, why := pivotInputs(wb, p)
			rule, fix := "pivot-source", "use Change Data Source in Excel before refreshing"
			if owner := owners[part]; owner != "" {
				rule, why, fix = "pivot-definition", "shares its definition with "+grid.QuoteSheet(owner), "recreate the copy in Excel"
			}
			owners[part] = s.Name
			if why != "" {
				f := checkFinding{Rule: rule, Severity: lint.Error, Sheet: s.Name, Message: fmt.Sprintf("pivot table %s %s; %s", p.Name, why, fix)}
				if p.Range.R1 != 0 {
					f.Cells = []string{p.Range.String()}
					f.Count = 1
				}
				out = append(out, f)
			}
		}
	}
	return out
}

// Compare stored values, not freshly computed results. The pivot has not
// been refreshed by calculating the workbook. Walk occupied cells on each
// side, including those that had no counterpart, never an entire column
// of blanks. Ignore a move of the same data (including a sheet rename).
func pivotDataChanged(a, b pivotInput) bool {
	if a.sheet == nil || b.sheet == nil {
		return a != b
	}
	if a.cells.Rows() != b.cells.Rows() || a.cells.Cols() != b.cells.Cols() {
		return true
	}
	changed := false
	a.sheet.Each(a.cells, func(row, col int, v *grid.Cell) {
		if !changed {
			w := b.sheet.Get(row-a.cells.R1+b.cells.R1, col-a.cells.C1+b.cells.C1)
			changed = v.Kind != w.Kind || v.Num != w.Num || v.Text != w.Text || v.Bool != w.Bool || v.Pending != w.Pending || v.Formula != w.Formula
		}
	})
	if !changed {
		b.sheet.Each(b.cells, func(row, col int, _ *grid.Cell) {
			if !changed {
				v := a.sheet.Get(row-b.cells.R1+a.cells.R1, col-b.cells.C1+a.cells.C1)
				changed = v.IsEmpty()
			}
		})
	}
	return changed
}

// pivotChanges supplements the ordinary feature comparison (which sees
// a pivot removed, not what happened to its source) for both reports.
// Count a broken pivot only once, even with several missing sources.
func pivotChanges(before, after *grid.Workbook, renamed map[string]string) (lost []lostFeature, changed []changedFeature) {
	if before == nil || after == nil {
		return
	}
	seen := map[[2]pivotInput]bool{}
	for _, s := range before.Sheets {
		if len(s.Pivots) == 0 {
			continue
		}
		name := s.Name
		if to, ok := renamed[strings.ToLower(name)]; ok {
			name = to
		}
		now := after.Sheet(name)
		if now == nil {
			continue
		}
		for _, p := range s.Pivots {
			i := slices.IndexFunc(now.Pivots, func(q grid.Pivot) bool { return strings.EqualFold(p.Name, q.Name) })
			if i < 0 {
				continue
			}
			q := now.Pivots[i]
			old, was := pivotInputs(before, p)
			next, why := pivotInputs(after, q)
			where := grid.FormatRef(now.Name, q.Range)
			if why != "" {
				if was == "" {
					lost = append(lost, lostFeature{Kind: xlsx.FeaturePivot, Where: where, What: q.Name + " " + why + "; use Change Data Source in Excel"})
				}
				continue
			}
			source := ""
			if len(old) != len(next) {
				source = "another source"
			} else {
				for j, in := range next {
					pair := [2]pivotInput{old[j], in}
					if _, ok := seen[pair]; !ok {
						seen[pair] = pivotDataChanged(old[j], in)
					}
					if seen[pair] {
						source = old[j].name
						break
					}
				}
			}
			if source != "" && was == "" {
				changed = append(changed, changedFeature{Kind: xlsx.FeaturePivot, Where: where, What: q.Name, Before: p.Name + " read " + source, After: "source changed; figures may be stale; refresh in Excel"})
			}
		}
	}
	return
}
