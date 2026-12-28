package engine

import (
	"strings"
)

// What a formula's text says, for checks that read formulas (lint) rather
// than compute them.

// A RefArg is a reference given directly as an argument.
type RefArg struct {
	Sheet string // "" for the formula's own sheet
	Area  Area
}

// A Call is a function call with the references given directly as its
// arguments: SUM(B2:B9,D4) gives B2:B9 and D4.
type Call struct {
	Func string // upper case, without storage prefixes
	Refs []RefArg
}

// Calls lists the function calls of a formula, outermost first.
func Calls(text string) ([]Call, error) {
	n, err := parseOwn(text)
	if err != nil {
		return nil, err
	}
	var out []Call
	var walk func(n *node)
	walk = func(n *node) {
		if n.kind == nCall {
			c := Call{Func: strings.ToUpper(bareName(n.str))}
			for _, a := range n.args {
				if r, ok := refArg(a); ok {
					c.Refs = append(c.Refs, r)
				}
			}
			out = append(out, c)
		}
		for _, a := range n.args {
			walk(a)
		}
	}
	walk(n)
	return out, nil
}

// Reference tells whether a formula is a reference alone (=Budget!N9).
func Reference(text string) (RefArg, bool) {
	n, err := parseOwn(text)
	if err != nil {
		return RefArg{}, false
	}
	return refArg(n)
}

// rangeResult tells whether a call gives a reference of several cells, and
// its size where known: INDEX with its row or column left out or 0
// (INDEX(T2:T600,,3), a column), OFFSET of more than one cell.
func rangeResult(name string, args []*node) (Area, bool) {
	zero := func(i int) bool {
		return i >= len(args) || args[i].kind == nMissing || args[i].kind == nNum && args[i].num == 0
	}
	big := func(i int) bool { return i < len(args) && args[i].kind == nNum && args[i].num > 1 }
	switch name {
	case "INDEX":
		if len(args) == 0 {
			return Area{}, false
		}
		r, ok := refArg(args[0])
		if !ok {
			return Area{}, false
		}
		rows, cols := r.Area.Rows(), r.Area.Cols()
		n := 1
		switch {
		case len(args) == 1:
			n = rows * cols
		case len(args) == 2 && (rows == 1 || cols == 1):
			// INDEX(A2:A9, 3): one cell of a line; 0 is all of it.
			if zero(1) {
				n = rows * cols
			}
		case len(args) == 2:
			n = cols // a row of the area, or all of it
			if zero(1) {
				n = rows * cols
			}
		default:
			if zero(1) {
				n *= rows
			}
			if zero(2) {
				n *= cols
			}
		}
		return Area{R1: 1, C1: 1, R2: n, C2: 1}, n > 1
	case "OFFSET":
		if big(3) || big(4) {
			return Area{R1: 1, C1: 1, R2: 2, C2: 1}, true
		}
		if len(args) > 0 && !(len(args) > 3 && args[3].kind != nMissing) && !(len(args) > 4 && args[4].kind != nMissing) {
			if r, ok := refArg(args[0]); ok && r.Area.Rows()*r.Area.Cols() > 1 {
				return r.Area, true
			}
		}
	}
	return Area{}, false
}

// refArg reads a reference node: an area, or two joined by a colon on one
// sheet.
func refArg(n *node) (RefArg, bool) {
	switch {
	case n.kind == nRef:
		return RefArg{Sheet: n.sheet, Area: n.area}, true
	case n.kind == nBinary && n.str == ":" && len(n.args) == 2:
		a, ok1 := refArg(n.args[0])
		b, ok2 := refArg(n.args[1])
		if !ok1 || !ok2 || !strings.EqualFold(a.Sheet, b.Sheet) && b.Sheet != "" {
			return RefArg{}, false
		}
		return RefArg{Sheet: a.Sheet, Area: norm(Area{
			R1: min(a.Area.R1, b.Area.R1), C1: min(a.Area.C1, b.Area.C1),
			R2: max(a.Area.R2, b.Area.R2), C2: max(a.Area.C2, b.Area.C2),
		})}, true
	}
	return RefArg{}, false
}

// FixedTargets gives the cells INDIRECT and OFFSET can read when their
// addresses depend on the formula's position alone. It is for deciding
// whether a later write can change an answer, not for recalculation: these
// functions are still volatile. Reject any use that could extend a reference
// (a colon, SUMIF, ...), or whose address would need workbook data.
func FixedTargets(text string, row, col int) ([]RefArg, bool) {
	root, err := parseOwn(text)
	if err != nil {
		return nil, false
	}
	var refs []RefArg
	var walk func(*node) bool
	walk = func(n *node) bool {
		switch n.kind {
		case nNum, nStr, nBool, nMissing, nErr, nUnary, nPercent:
		case nRef:
			return n.area.Rows() == 1 && n.area.Cols() == 1
		case nBinary:
			if n.str == ":" {
				return false
			}
		case nCall:
			if n.param {
				return false
			}
			switch n.str {
			case "INDIRECT", "OFFSET":
				r, ok := fixedTarget(n, row, col)
				if !ok || r.Area.Rows() != 1 || r.Area.Cols() != 1 {
					return false
				}
				refs = append(refs, r)
				return true
			case "ROW", "COLUMN", "SUM", "AVERAGE", "MIN", "MAX", "IF", "IFERROR", "ROUND", "NOW", "TODAY":
			default:
				return false
			}
		default:
			return false
		}
		for _, a := range n.args {
			if !walk(a) {
				return false
			}
		}
		return true
	}
	if !walk(root) || len(refs) == 0 {
		return nil, false
	}
	return refs, true
}

// positionOnly lets the ordinary evaluator do the arithmetic, including
// forming text like "D"&ROW(), without a book to read.
func positionOnly(n *node) bool {
	switch n.kind {
	case nNum, nStr, nBool, nUnary, nPercent:
	case nBinary:
		switch n.str {
		case "+", "-", "*", "/", "&":
		default:
			return false
		}
	case nCall:
		if !n.excels("ADDRESS") {
			return !n.param && isRow(n) && len(n.args) == 0
		}
	default:
		return false
	}
	for _, a := range n.args {
		if !positionOnly(a) {
			return false
		}
	}
	return true
}

func fixedTarget(n *node, row, col int) (RefArg, bool) {
	e := Engine{Plain: true}
	arg := func(a *node) Value {
		if !positionOnly(a) {
			return errv(ErrRef)
		}
		v, _ := e.evalOnce("", row, col, a, false, Area{})
		return v
	}
	if n.str == "INDIRECT" && len(n.args) == 1 {
		if v := arg(n.args[0]); v.Kind == Text {
			// One A1 reference, not a name, a spill or a computed range.
			if ts, err := lex(closeUp(v.Str)); err == nil && len(ts) == 2 && ts[0].kind == tRef && !ts[0].spill && !isExternal(ts[0].sheet) {
				return RefArg{Sheet: ts[0].sheet, Area: ts[0].area}, true
			}
		}
	}
	if n.str == "OFFSET" && len(n.args) >= 3 && len(n.args) <= 5 && n.args[0].kind == nRef {
		base := n.args[0]
		args := []Value{{Kind: Ref, Ref: &RefV{Sheet: base.sheet, Areas: []Area{base.area}}}}
		for _, a := range n.args[1:] {
			if a.kind == nMissing {
				args = append(args, Value{Kind: Empty, Str: missing})
			} else if v := arg(a); v.Kind == Number {
				args = append(args, v)
			} else {
				return RefArg{}, false
			}
		}
		if v := offset(args); v.Kind == Ref {
			return RefArg{Sheet: v.Ref.Sheet, Area: v.Ref.Areas[0]}, true
		}
	}
	return RefArg{}, false
}
