package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// leftBehind says what the session's edits moved cells away from, as Excel
// does or does not (docs/what-follows.md): links that still go to the address
// they were given, what is drawn over cells cut and pasted, and a filter that
// went with its header row or its column. before are the features with the
// names renamed since, after those of the file now.
func (s *session) leftBehind(before, after []xlsx.Feature) []string {
	if len(s.ops) == 0 || s.uncounted {
		return nil
	}
	renamed := s.renamed()
	// sheetNow is a sheet's name now: "" when it was deleted.
	sheetNow := func(name string) string {
		if now, ok := renamed[strings.ToLower(name)]; ok {
			return now
		}
		return name
	}
	type at struct{ kind, sheet, where, what string }
	have := map[at]bool{}
	for _, f := range after {
		have[at{f.Kind, strings.ToLower(f.Sheet), f.Where, f.What}] = true
	}
	var links, stay []string
	var out []string
	for _, f := range before {
		on := sheetNow(f.Sheet)
		if on == "" {
			continue
		}
		switch f.Kind {
		case xlsx.FeatureLink:
			to := strings.TrimPrefix(f.What, "to ")
			if strings.ContainsAny(to, "#:") && !strings.Contains(to, "!") || strings.Contains(to, "#") || strings.Contains(to, "://") {
				continue // to a page or a file
			}
			now := s.shiftRef(f.Sheet, to)
			if now == "" || strings.ReplaceAll(now, "$", "") == strings.ReplaceAll(to, "$", "") || sameRef(now, to) {
				continue
			}
			where := unqualified(s.shiftRef(f.Sheet, grid.QuoteSheet(f.Sheet)+"!"+f.Where))
			for _, sheet := range []string{on, s.sheetOf(f.Sheet, f.Where)} {
				if where != "" && have[at{f.Kind, strings.ToLower(sheet), where, f.What}] {
					links = append(links, fmt.Sprintf("%s to %s (its cells are now %s)", grid.QuoteSheet(sheet)+"!"+where, to, now))
					break
				}
			}
		case xlsx.FeatureFilter:
			if !strings.HasPrefix(f.What, "filter on") {
				continue
			}
			set, any := false, false
			for _, g := range after {
				if g.Kind == xlsx.FeatureTable && strings.EqualFold(g.Sheet, on) && tookFilter(g, s.shiftRef(f.Sheet, f.Where)) {
					any, set = true, set || strings.HasPrefix(g.Filter, "filter on")
				}
				if g.Kind == f.Kind && strings.EqualFold(g.Sheet, on) {
					any, set = true, set || strings.HasPrefix(g.What, "filter on")
				}
			}
			ref := grid.QuoteSheet(f.Sheet) + "!" + f.Where
			switch {
			case !any && s.shiftRef(f.Sheet, ref) != "":
				out = append(out, fmt.Sprintf("the filter on %s went with its header row, and the rows it hid show, as in Excel", ref))
			case any && !set:
				out = append(out, fmt.Sprintf("the filter set on %s went with its column, and the rows it hid show, as in Excel", ref))
			}
		case xlsx.FeatureSparkline, xlsx.FeatureChart, xlsx.FeatureShape, xlsx.FeaturePicture, xlsx.FeatureProtected:
			r, err := grid.ParseRange(f.Where)
			if err != nil || !have[at{f.Kind, strings.ToLower(on), f.Where, f.What}] {
				continue
			}
			if f.Kind == xlsx.FeatureSparkline {
				// In an overlapping move a different sparkline can now
				// occupy the old cell. Look for this one at its destination.
				to := s.shiftRef(f.Sheet, f.Where)
				if to != f.Where && have[at{f.Kind, strings.ToLower(s.sheetOf(f.Sheet, f.Where)), unqualified(to), f.What}] {
					continue
				}
			}
			for _, op := range s.ops {
				if op.Move && strings.EqualFold(op.Sheet, f.Sheet) && op.Src.Contains(r.R1, r.C1) && op.Src.Contains(r.R2, r.C2) {
					what := strings.ReplaceAll(f.Kind, "_", " ") + " " + grid.QuoteSheet(on) + "!" + f.Where
					if (f.Kind == xlsx.FeatureShape || f.Kind == xlsx.FeaturePicture) && f.What != "" {
						what += " (" + f.What + ")"
					}
					stay = append(stay, what)
					break
				}
			}
		}
	}
	if n := len(links); n > 0 {
		out = append(out, fmt.Sprintf("%s still %s where %s did, as in Excel, which keeps the address a link was given: %s",
			plural(n, "link"), verb(n, "goes", "go"), verb(n, "it", "they"), listFew(links)))
	}
	if n := len(stay); n > 0 {
		out = append(out, fmt.Sprintf("only the cells moved: %s stayed where %s", listFew(stay), verb(n, "it was", "they were")))
	}
	return out
}

// sheetOf is the sheet a cell of the file before is on now.
func (s *session) sheetOf(sheet, cell string) string {
	now := s.shiftRef(sheet, grid.QuoteSheet(sheet)+"!"+cell)
	if i := strings.LastIndex(now, "!"); i >= 0 {
		return strings.ReplaceAll(strings.Trim(now[:i], "'"), "''", "'")
	}
	return sheet
}

func unqualified(ref string) string { return ref[strings.LastIndex(ref, "!")+1:] }

// sameRef tells whether two references are the same but for how they are
// written.
func sameRef(a, b string) bool {
	plain := func(s string) string { return strings.ToLower(strings.NewReplacer("$", "", "'", "").Replace(s)) }
	return plain(a) == plain(b)
}

func verb(n int, one, more string) string {
	if n == 1 {
		return one
	}
	return more
}

func listFew(of []string) string {
	const few = 4
	of = slices.Clone(of)
	if n := len(of); n > few {
		of = append(of[:few], fmt.Sprintf("%d more", n-few))
	}
	return strings.Join(of, ", ")
}

// tookFilter tells whether a table has the filter a sheet had at a range: from the same
// header cells, as rows may have come below since.
func tookFilter(t xlsx.Feature, at string) bool {
	was, err1 := grid.ParseRange(at)
	is, err2 := grid.ParseRange(t.FilterAt)
	return err1 == nil && err2 == nil && t.Filter != "" && was.R1 == is.R1 && was.C1 == is.C1 && was.C2 == is.C2
}
