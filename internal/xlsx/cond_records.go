package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Which rule each record is of. sheets writes a rule an element of its own, but
// Excel saves all the rules over the same cells in one, beside any a person made
// there. What moves or parts an element does it by all its rules at once, those of
// Excel 2010's part included, and each record goes as its own rule does.

// A condAt is a rule of a section: the element, and which of its rules; -1 for
// none.
type condAt struct{ block, rule int }

// rulesOf finds the rule of each record of the section's sheet. Several can be over
// the same cells: a rule that says what the record says is its own; what is left
// goes by kind and order, from the last, as sheets puts its rules after the others.
func (sec *condSection) rulesOf(recs []Record) []condAt {
	out := make([]condAt, len(recs))
	for i := range out {
		out[i] = condAt{-1, -1}
	}
	type candidate struct {
		at   condAt
		rs   []grid.Range
		rule xCondRule
		used bool
	}
	var all []*candidate
	if sec == nil || len(recs) == 0 {
		return out
	}
	for i, el := range sec.blocks {
		rs := sqrefRanges(condSqref(el))
		if len(rs) == 0 || !slices.ContainsFunc(recs, func(rec Record) bool { return sameCells(rec.Areas, rs) }) {
			continue
		}
		for k, m := range cfRuleEl.FindAll(el, -1) {
			c := &candidate{at: condAt{i, k}, rs: rs}
			if xml.Unmarshal(m, &c.rule) == nil && !c.rule.banding() {
				all = append(all, c)
			}
		}
	}
	of := func(rec Record) (rule, bool) {
		at := topLeft(rec.Areas)
		ru, err := parseRule(rec.Args, grid.Range{R1: at[0], C1: at[1], R2: at[0], C2: at[1]})
		return ru, err == nil
	}
	for i, rec := range recs {
		ru, ok := of(rec)
		if !ok {
			continue
		}
		for _, c := range all {
			if !c.used && sameCells(rec.Areas, c.rs) && c.rule.says(ru) {
				out[i], c.used = c.at, true
				break
			}
		}
	}
	for i := len(recs) - 1; i >= 0; i-- {
		if out[i].block >= 0 {
			continue
		}
		ru, ok := of(recs[i])
		for k := len(all) - 1; k >= 0; k-- {
			if c := all[k]; !c.used && sameCells(recs[i].Areas, c.rs) && (!ok || c.rule.Type == ru.xmlType()) {
				out[i], c.used = c.at, true
				break
			}
		}
	}
	return out
}

func (r xCondRule) banding() bool {
	return r.Type == "expression" && len(r.Formulas) == 1 && bandFormula.MatchString(r.Formulas[0])
}

// xmlType is the type a file gives a rule sheets makes.
func (ru rule) xmlType() string {
	switch t := ru.opts.Type; t {
	case "formula":
		return "expression"
	case "cell":
		return "cellIs"
	case "top", "bottom":
		return "top10"
	case "average":
		return "aboveAverage"
	case "duplicate":
		return "duplicateValues"
	case "unique":
		return "uniqueValues"
	case "2_color_scale", "3_color_scale":
		return "colorScale"
	case "data_bar":
		return "dataBar"
	case "icon_set":
		return "iconSet"
	default:
		return t
	}
}

var cellOperators = map[string]string{"<": "lessThan", "<=": "lessThanOrEqual", ">": "greaterThan", ">=": "greaterThanOrEqual",
	"=": "equal", "<>": "notEqual", "between": "between", "not between": "notBetween"}

// says tells whether a rule of a file has the condition of one sheets makes.
func (r xCondRule) says(ru rule) bool {
	o := ru.opts
	if r.Type != ru.xmlType() {
		return false
	}
	// Excel writes a formula its own way: Data!A1 as 'Data'!A1 after a :, no blanks.
	plain := func(f string) string { return strings.ToLower(strings.NewReplacer(" ", "", "'", "").Replace(f)) }
	has := func(fs ...string) bool {
		return slices.EqualFunc(r.Formulas, fs, func(a, b string) bool { return plain(a) == plain(b) })
	}
	colour := func(a, b string) bool { return strings.EqualFold(rgb6(a), strings.TrimPrefix(b, "#")) }
	switch o.Type {
	case "formula":
		return has(o.Criteria)
	case "cell":
		if r.Operator != cellOperators[o.Criteria] {
			return false
		}
		if o.MinValue != "" || o.MaxValue != "" {
			return has(o.MinValue, o.MaxValue)
		}
		return has(o.Value)
	case "top", "bottom":
		return truthy(r.Bottom) == (o.Type == "bottom") && truthy(r.Percent) == o.Percent && r.Rank == o.Value
	case "average":
		return (r.AboveAverage == "" || truthy(r.AboveAverage)) == o.AboveAverage
	case "2_color_scale", "3_color_scale":
		want := []string{o.MinColor, o.MidColor, o.MaxColor}
		if o.Type == "2_color_scale" {
			want = []string{o.MinColor, o.MaxColor}
		}
		if r.ColorScale == nil || len(r.ColorScale.Colors) != len(want) {
			return false
		}
		for i, c := range r.ColorScale.Colors {
			if !colour(c.RGB, want[i]) {
				return false
			}
		}
	case "data_bar":
		return r.DataBar != nil && colour(r.DataBar.Color.RGB, o.BarColor)
	case "icon_set":
		return r.IconSet != nil && r.IconSet.Set == o.IconStyle
	}
	return true
}

// idsIn are the ids in an element, which Excel 2010's part of a rule shares with it.
func idsIn(el []byte) (ids []string) {
	for _, m := range x14IDs.FindAllSubmatch(el, -1) {
		ids = append(ids, strings.ToUpper(string(m[2])))
	}
	return ids
}

// partsIn finds, for each of Excel 2010's elements, the first of the section's own
// that it holds more of: -1 for a rule by itself.
func (sec *condSection) partsIn() []int {
	of := map[string]int{}
	for i, el := range sec.blocks {
		for _, id := range idsIn(el) {
			if _, ok := of[id]; !ok {
				of[id] = i
			}
		}
	}
	out := make([]int, len(sec.ext))
	for k, el := range sec.ext {
		out[k] = -1
		for _, id := range idsIn(el) {
			if i, ok := of[id]; ok {
				out[k] = i
				break
			}
		}
	}
	return out
}

// choices are how the edit moves each element of a section, nil ones left out of
// account: one rule that would read above the sheet has all of its element, and
// Excel 2010's part of it, moved the plain way (see lineEdit.lift).
func (le lineEdit) choices(sec *condSection) (blocks, ext []lineEdit) {
	blocks, ext = slices.Repeat([]lineEdit{le}, len(sec.blocks)), slices.Repeat([]lineEdit{le}, len(sec.ext))
	if le.lift == nil {
		return blocks, ext
	}
	loses := func(el []byte) bool {
		return el != nil && bytes.Count(le.moved(el), []byte("#REF!")) > bytes.Count(el, []byte("#REF!"))
	}
	parts := sec.partsIn()
	for i, el := range sec.blocks {
		if loses(el) {
			blocks[i] = *le.plain
		}
	}
	for k, el := range sec.ext {
		if i := parts[k]; loses(el) {
			ext[k] = *le.plain
			if i >= 0 {
				blocks[i] = *le.plain
			}
		}
	}
	for k, i := range parts {
		if i >= 0 {
			ext[k] = blocks[i]
		}
	}
	return blocks, ext
}

// moveConds moves the conditional formats of a section and their records, each
// record as its rule; the section keeps its places, with nil for what went. Of a
// record whose cells all went it gives none.
func (le lineEdit) moveConds(sec *condSection, recs []Record) map[string]Record {
	if len(recs) == 0 && le.splitAdjacent(sec) {
		return nil
	}
	blocks, ext := le.choices(sec)
	at := sec.rulesOf(recs)
	out := map[string]Record{}
	for i, rec := range recs {
		use := le
		if k := at[i].block; k >= 0 {
			use = blocks[k]
		}
		if now, ok := use.moveCond(rec); ok {
			out[rec.name] = now
		}
	}
	move := func(list [][]byte, by []lineEdit) {
		for i, el := range list {
			if el != nil {
				list[i] = by[i].moved(el)
			}
		}
	}
	move(sec.blocks, blocks)
	move(sec.ext, ext)
	return out
}

// dropGone leaves out the elements that went.
func (sec *condSection) dropGone() {
	gone := func(el []byte) bool { return el == nil }
	sec.blocks, sec.ext = slices.DeleteFunc(sec.blocks, gone), slices.DeleteFunc(sec.ext, gone)
}

// ---- records that cannot be kept ----

// tooLong says why a workbook cannot hold a record: "" when it can.
func (r Record) tooLong() string {
	switch {
	case len(r.Text()) > maxRecordText:
		return "it is too long for a workbook to remember"
	case tooManyAreas(r, r.Areas):
		return "its cells are too many ranges for a workbook to remember"
	}
	return ""
}

// lost is the word on a record that could not be kept: fmt goes by the records.
func (r Record) lost() string {
	what := strings.Join(r.Args, " ")
	if rs := []rune(what); len(rs) > 50 {
		what = string(rs[:47]) + "…"
	}
	at := refText(r.Sheet, r.Areas[:min(len(r.Areas), 3)])
	if n := len(r.Areas) - 3; n > 0 {
		at += fmt.Sprintf(" and %s", countOf(n, "more range"))
	}
	switch r.Kind {
	case "cond":
		return fmt.Sprintf("the conditional format %s on %s stays, but sheets fmt will take it off: %s", what, at, r.tooLong())
	case unbanded:
		return fmt.Sprintf("sheets fmt will lay its banded rows on %s again: %s", at, r.tooLong())
	}
	return fmt.Sprintf("the styling %s on %s stays, but sheets fmt will not keep it: %s", what, at, r.tooLong())
}

// addRecord is addRecord for an edit: what cannot be kept is said.
func (e *Editor) addRecord(rec Record) error {
	kept, err := addRecord(e.f.beside(), rec)
	if err == nil && !kept {
		e.lostRecord(rec)
	}
	return err
}

func (e *Editor) lostRecord(rec Record) {
	if what := rec.lost(); !slices.Contains(e.did, what) {
		e.note(what)
	}
}

// setAreas points an entry at other areas of its sheet, keeping its place
// in the record; with none left the entry goes, and with too many it goes and is said.
func (e *Editor) setAreas(rec Record, areas []grid.Range) error {
	if err := dropRecords(e.f.beside(), rec.name); err != nil || len(areas) == 0 {
		return err
	}
	rec.Areas = areas
	return e.putRecord(rec)
}

// putRecord writes an entry under its own name, or says that it cannot be kept.
func (e *Editor) putRecord(rec Record) error {
	if rec.tooLong() != "" {
		e.lostRecord(rec)
		return dropRecords(e.f.beside(), rec.name)
	}
	return e.f.beside().SetDefinedName(rec.definedName())
}

// apartConds gives the rules of people their own elements where Excel put them in
// one with rules of the records, for what carries the recorded ones by themselves.
func (e *Editor) apartConds(sheet string) {
	sec := e.patches.conds[sheet]
	if sec == nil {
		return
	}
	recs := e.condRecords(sheet)
	mine := map[condAt]bool{}
	for _, at := range sec.rulesOf(recs) {
		mine[at] = true
	}
	var out [][]byte
	for i, el := range sec.blocks {
		n := len(cfRuleEl.FindAll(el, -1))
		own := 0
		for k := range n {
			if mine[condAt{i, k}] {
				own++
			}
		}
		if own == 0 || own == n {
			out = append(out, el)
			continue
		}
		out = append(out, onlyRules(el, func(k int) bool { return mine[condAt{i, k}] }), onlyRules(el, func(k int) bool { return !mine[condAt{i, k}] }))
	}
	sec.blocks = out
}

// onlyRules is an element with those of its rules that keep takes, by their order.
func onlyRules(el []byte, keep func(k int) bool) []byte {
	k := -1
	return cfRuleEl.ReplaceAllFunc(bytes.Clone(el), func(m []byte) []byte {
		if k++; keep(k) {
			return m
		}
		return nil
	})
}

// condTexts are the formulas an element of rules parts by: its own, those of Excel
// 2010's parts of it, and those of the records of its rules. of takes them apart
// again.
func condTexts(el []byte, ext [][]byte, recs []Record) (all []string, of func(fs []string) [][]string) {
	lists := [][]string{elFormulas(el)}
	for _, x := range ext {
		lists = append(lists, elFormulas(x))
	}
	for _, rec := range recs {
		lists = append(lists, recFormulas(rec))
	}
	return slices.Concat(lists...), func(fs []string) (out [][]string) {
		for _, l := range lists {
			out, fs = append(out, fs[:len(l):len(l)]), fs[len(l):]
		}
		return out
	}
}

var x14RuleEl = regexp.MustCompile(`(?s)<x14:cfRule\b[^>]*/>|<x14:cfRule\b.*?</x14:cfRule>`)

// withoutID is an element of Excel 2010's without the rule of an id: nil when it
// holds no other.
func withoutID(el []byte, id string) []byte {
	if el == nil || !slices.Contains(idsIn(el), id) {
		return el
	}
	el = x14RuleEl.ReplaceAllFunc(bytes.Clone(el), func(m []byte) []byte {
		if slices.Contains(idsIn(m), id) {
			return nil
		}
		return m
	})
	if !cfRuleTag.Match(el) {
		return nil
	}
	return el
}

// recordEdits are the edits that move a record of a conditional format, one for each
// of the editor's: those its rule's element takes (see choices). The sheet's part is
// read for it only where that can matter: rows put in at the top of a table, right
// where the rule begins.
func (s *StreamEditor) recordEdits(rec Record, edits []lineEdit) []lineEdit {
	if !slices.ContainsFunc(edits, func(le lineEdit) bool { return le.lift != nil }) {
		return edits
	}
	if s.condsRead == nil {
		s.condsRead = map[string][]map[string]lineEdit{}
	}
	k := strings.ToLower(rec.Sheet)
	by, ok := s.condsRead[k]
	if !ok || len(by) != len(edits) {
		by = nil
		var recs []Record
		all, _, _ := s.p.records()
		for _, r := range all {
			if r.Kind == "cond" && strings.EqualFold(r.Sheet, rec.Sheet) {
				recs = append(recs, r)
			}
		}
		sec := &condSection{}
		for name, part := range s.parts {
			if strings.EqualFold(name, rec.Sheet) && len(recs) > 0 {
				if b, err := s.p.read(part); err == nil {
					sec, _ = condsIn(b)
				}
			}
		}
		at := sec.rulesOf(recs)
		for _, le := range edits {
			blocks, _ := le.choices(sec)
			use := map[string]lineEdit{}
			for i, r := range recs {
				if b := at[i].block; b >= 0 {
					use[r.name] = blocks[b]
				}
			}
			by = append(by, use)
			le.moveConds(sec, recs)
		}
		s.condsRead[k] = by
	}
	out := slices.Clone(edits)
	for i := range out {
		if use, ok := by[i][rec.name]; ok {
			out[i] = use
		}
	}
	return out
}
