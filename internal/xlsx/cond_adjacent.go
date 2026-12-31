package xlsx

import (
	"bytes"
	"strconv"

	"github.com/eemax/sheets/internal/formula"
)

// Excel splits an expression comparing a row with its successor when
// the successor goes. Only the row immediately above the gap gets #REF!.
// Reusing that formula for every remaining cell also destroys the rule
// when a second edit deletes the exceptional row itself.
//
// Handle a standalone expression, without paired extensions or a sheets
// record. A single contiguous gap can be located by the length of the
// surviving prefix, without enumerating a column of blank cells.
func (le lineEdit) splitAdjacent(sec *condSection) bool {
	if len(sec.blocks) != 1 || len(sec.ext) != 0 {
		return false
	}
	el := sec.blocks[0]
	if bytes.Count(el, []byte("<cfRule ")) != 1 || !bytes.Contains(el, []byte(`type="expression"`)) || bytes.Contains(el, []byte("<extLst")) {
		return false
	}
	rs := sqrefRanges(condSqref(el))
	if len(rs) != 1 {
		return false
	}
	r := rs[0]
	now, ok := le.place(r)
	if !ok || now.Rows() >= r.Rows() || now.Rows() < 2 || now.Cols() != r.Cols() {
		return false
	}
	valid, next := true, false
	ruleFormulas(el, func(f string) string {
		rows, _, ranges := formula.RelativeRefs(f, r.R1, r.C1)
		valid = valid && !ranges
		for _, d := range rows {
			next = next || d == 1
			valid = valid && (d == 0 || d == 1)
		}
		return f
	})
	if !valid || !next {
		return false
	}
	lo, hi := r.R1, r.R2
	for lo < hi {
		mid := (lo + hi) / 2
		pre := r
		pre.R2 = mid
		if m, ok := le.place(pre); ok && m.Rows() == pre.Rows() {
			lo = mid + 1
		} else {
			hi = mid
		}
	}
	if lo == r.R1 {
		return false
	}
	tail := r
	tail.R1 = lo
	first, _ := le.first(tail)
	if _, ok := le.place(tail); !ok {
		first = r.R2 + 1
	}
	if first-lo != r.Rows()-now.Rows() {
		return false
	}
	exception := r
	exception.R1, exception.R2 = lo-1, lo-1
	at := func(row int, sq string) []byte {
		block := withSqref(el, func(string) string { return sq })
		block = ruleFormulas(block, func(f string) string { return formula.Shift(f, row-r.R1, 0) })
		return le.moved(block)
	}
	bad := at(lo-1, exception.String())
	if bytes.Count(bad, []byte("#REF!")) <= bytes.Count(el, []byte("#REF!")) {
		return false
	}
	var rest string
	anchor := r.R1
	if lo > r.R1+1 {
		pre := r
		pre.R2 = lo - 2
		rest = pre.String()
	}
	if first <= r.R2 {
		tail.R1 = first
		if rest != "" {
			rest += " "
		} else {
			anchor = first
		}
		rest += tail.String()
	}
	good := at(anchor, rest)
	if good == nil {
		return false
	}
	priority := sec.lastPriority() + 1
	bad = priorityAt.ReplaceAll(bad, []byte(` priority="`+strconv.Itoa(priority)+`"`))
	sec.blocks = [][]byte{good, bad}
	return true
}
