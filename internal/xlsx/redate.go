package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// Redated is a rule whose dates moved.
type Redated struct {
	Range string `json:"range"`
	Was   string `json:"was"`
	Now   string `json:"now"`
}

// RedateResult is what Redate did: the file, and the rules.
type RedateResult struct {
	Before, After []byte
	Sheet         string
	Rules         []Redated
	// Says are the messages of validations that still name a date or month.
	Says []string
}

// Redate moves the days that a sheet's validations and conditional formats
// have written out by whole months, the last of a month to the last of
// another: April's sheet, copied from March's, then checks April's dates.
// Rules that read a cell, and the cells, stay.
func Redate(path, sheet string, months int, dryRun bool) (*RedateResult, error) {
	data, err := readFile(path)
	if err != nil {
		return nil, err
	}
	l, err := readLines(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	defer l.close()
	s := l.sheet(sheet)
	if s == nil {
		if _, ok := l.parts[sheet]; ok {
			return nil, fmt.Errorf("%s has no rules", grid.QuoteSheet(sheet))
		}
		return nil, fmt.Errorf("sheet %q not found (sheets: %s)", sheet, strings.Join(l.names(), ", "))
	}
	res := &RedateResult{Before: data, Sheet: s.name}
	day := func(d time.Time) time.Time { return addMonths(d, months) }
	// formulas moves the days in a rule's formulas and notes it once.
	formulas := func(el []byte, where string, serials bool) []byte {
		var was, now []string
		out := ruleFormulaEl.ReplaceAllFunc(el, func(m []byte) []byte {
			g := ruleFormulaEl.FindSubmatchIndex(m)
			text := html.UnescapeString(string(m[g[4]:g[5]]))
			to := text
			if d, ok := aDay(text, serials); ok && serialIt.MatchString(strings.TrimSpace(text)) {
				to = strconv.Itoa(int(day(d).Sub(dayOf(0)).Hours() / 24))
				was, now = append(was, d.Format(isoDay)), append(now, day(d).Format(isoDay))
			} else {
				to = dateLit.ReplaceAllStringFunc(text, func(x string) string {
					d, ok := aDay(x, false)
					if !ok {
						return x
					}
					n := day(d)
					was, now = append(was, d.Format(isoDay)), append(now, n.Format(isoDay))
					return fmt.Sprintf("DATE(%d,%d,%d)", n.Year(), n.Month(), n.Day())
				})
			}
			if to == text {
				return m
			}
			return append(append(append([]byte{}, m[:g[4]]...), xmlEscape(to)...), m[g[5]:]...)
		})
		if len(was) > 0 {
			res.Rules = append(res.Rules, Redated{where, strings.Join(was, " to "), strings.Join(now, " to ")})
		}
		return out
	}
	tail := validationEl.ReplaceAllFunc(s.tail, func(el []byte) []byte {
		a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))
		n := len(res.Rules)
		out := formulas(el, a["sqref"], a["type"] == "date")
		if len(res.Rules) > n {
			for _, k := range []string{"promptTitle", "prompt", "errorTitle", "error"} {
				if t := html.UnescapeString(a[k]); t != "" && namesTime(t) {
					res.Says = append(res.Says, t)
				}
			}
		}
		return out
	})
	tail = condTag.ReplaceAllFunc(tail, func(blk []byte) []byte {
		where := attrsOf(string(blk[:bytes.IndexByte(blk, '>')+1]))["sqref"]
		return cfRuleEl.ReplaceAllFunc(blk, func(el []byte) []byte {
			a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))
			return formulas(el, where, a["type"] == "cellIs" && s.dateCells(where))
		})
	})
	tail = x14Validation.ReplaceAllFunc(tail, func(el []byte) []byte {
		where := ""
		if sq := x14Sqref.FindSubmatch(el); sq != nil {
			where = strings.TrimSpace(string(sq[1]))
		}
		a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))
		return formulas(el, where, a["type"] == "date")
	})
	if len(res.Rules) == 0 {
		return nil, fmt.Errorf("no rule of %s has a date written in it", grid.QuoteSheet(s.name))
	}
	part := ""
	for n, p := range l.parts {
		if strings.EqualFold(n, s.name) {
			part = p
		}
	}
	parts := map[string][]byte{strings.ToLower(part): append(append([]byte{}, s.b...), tail...)}
	// What sheets keeps of the rules cond made, for fmt to put back.
	wbPath, _, _, err := l.p.workbookParts()
	if err != nil {
		return nil, err
	}
	wb, err := l.p.raw(wbPath)
	if err != nil {
		return nil, err
	}
	recs, _, err := rawRecords(data)
	if err != nil {
		return nil, err
	}
	for _, r := range recs {
		if r.Kind != "cond" || !strings.EqualFold(r.Sheet, s.name) {
			continue
		}
		i := bytes.Index(wb, []byte(`name="`+r.name+`"`))
		if i < 0 {
			continue
		}
		end := i + bytes.IndexByte(wb[i:], '>')
		tag := anyISO.ReplaceAllFunc(wb[i:end], func(m []byte) []byte {
			d, err := time.Parse(isoDay, string(m))
			if err != nil {
				return m
			}
			return []byte(day(d).Format(isoDay))
		})
		wb = append(append(append([]byte{}, wb[:i]...), tag...), wb[end:]...)
	}
	parts[strings.ToLower(wbPath)] = wb
	res.After, err = l.p.saveParts(path, data, parts, dryRun)
	return res, err
}

// namesTime tells whether a text names a year, a day or a month.
func namesTime(t string) bool {
	if anyISO.MatchString(t) {
		return true
	}
	for _, w := range strings.FieldsFunc(strings.ToLower(t), func(r rune) bool { return !(r >= 'a' && r <= 'z' || r >= '0' && r <= '9') }) {
		if len(w) == 4 && (strings.HasPrefix(w, "19") || strings.HasPrefix(w, "20")) || len(w) == 2 && w[0] == 'q' && w[1] >= '1' && w[1] <= '4' {
			return true
		}
		for m := time.January; m <= time.December; m++ {
			if n := strings.ToLower(m.String()); w == n || w == n[:3] && w != "may" && w != "mar" {
				return true
			}
		}
	}
	return false
}
