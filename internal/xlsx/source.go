package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// withTail is a sheet's part with something else after its cells.
func (l *linesBook) withTail(s *sheetLines, tail []byte) map[string][]byte {
	part := ""
	for n, p := range l.parts {
		if strings.EqualFold(n, s.name) {
			part = p
		}
	}
	return map[string][]byte{strings.ToLower(part): slices.Concat(s.head, s.b, tail)}
}

// SourceResult is what SetSource did.
type SourceResult struct {
	Before, After []byte
	Rules         []Redated // the ranges, and what each list read and reads
}

// SetSource gives the dropdowns that reach into a range another list to read,
// written as =Lists!$A$2:$A$9. Everything else they say (their messages, that
// they only warn, whether a blank will do) stays, and so do the cells they
// are on.
func SetSource(path, sheet string, on grid.Range, src string, dryRun bool) (*SourceResult, error) {
	src = strings.TrimPrefix(strings.TrimSpace(src), "=")
	if src == "" {
		return nil, fmt.Errorf("--source: give the list's cells, like =Lists!$A$2:$A$9")
	}
	if err := formula.Check(src); err != nil {
		return nil, fmt.Errorf("--source =%s: %v", src, err)
	}
	data, _, err := readForParts(path)
	if err != nil {
		return nil, err
	}
	l, err := readLines(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	defer l.close()
	if err := takesFormula(formula.ToFile(src), func(name string) error {
		for n := range l.parts {
			if strings.EqualFold(n, name) {
				return nil
			}
		}
		return fmt.Errorf("sheet %q not found", name)
	}); err != nil {
		return nil, fmt.Errorf("--source: %w", err)
	}
	s := l.sheet(sheet)
	if s == nil {
		return nil, fmt.Errorf("%s has no dropdown", grid.QuoteSheet(sheet))
	}
	res := &SourceResult{Before: data}
	give := func(el []byte, where string) []byte {
		if a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1])); a["type"] != "list" || !overlaps(sqrefRanges(where), []grid.Range{on}) {
			return el
		}
		g := ruleFormulaEl.FindSubmatchIndex(el)
		if g == nil {
			return el
		}
		was := html.UnescapeString(string(el[g[4]:g[5]]))
		res.Rules = append(res.Rules, Redated{where, was, src})
		return slices.Concat(el[:g[4]], xmlEscape(formula.ToFile(src)), el[g[5]:])
	}
	tail := validationEl.ReplaceAllFunc(s.tail, func(el []byte) []byte {
		return give(el, attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))["sqref"])
	})
	tail = x14Validation.ReplaceAllFunc(tail, func(el []byte) []byte {
		if sq := x14Sqref.FindSubmatch(el); sq != nil {
			return give(el, strings.TrimSpace(string(sq[1])))
		}
		return el
	})
	if len(res.Rules) == 0 {
		return nil, fmt.Errorf("no dropdown on %s (sheets validate --list shows the rules there are)", grid.FormatRef(s.name, on))
	}
	parts := l.withTail(s, tail)
	// It changes no result: what the stamp vouched for still holds.
	if st := l.p.stamped(); st != nil && !st.early {
		if err := l.p.restamp(parts, st.unsure); err != nil {
			return nil, err
		}
	}
	res.After, err = l.p.saveParts(path, data, parts, dryRun)
	return res, err
}
