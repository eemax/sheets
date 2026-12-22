package engine

import (
	"math"
	"strings"
)

// What functions make of several areas, =SUM((A1:A3,G1:G3)), where they take
// a reference or an array. Each was asked of Excel; one that was not is
// unknown.

// overAreas go through all of them.
var overAreas = nameSet(`SUM AVERAGE MAX MIN PRODUCT SUMSQ VAR VAR.S VAR.P VARP STDEV STDEV.S STDEV.P STDEVP GEOMEAN
	HARMEAN DEVSQ AVEDEV AVERAGEA MAXA MINA STDEVA STDEVPA VARA VARPA COUNT COUNTA AND OR XOR MEDIAN LARGE SMALL
	QUARTILE QUARTILE.INC QUARTILE.EXC PERCENTILE PERCENTILE.INC PERCENTILE.EXC RANK RANK.EQ RANK.AVG SUBTOTAL AGGREGATE
	NPV IRR MIRR FREQUENCY INDEX N T TYPE ISREF ISFORMULA`)

// noAreas answer an error, the same whatever the areas are.
var noAreas = map[string]string{}

func init() {
	for code, names := range map[string]string{
		ErrValue: `TAKE DROP COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS COUNTBLANK OFFSET MODE MODE.SNGL
			CONCAT TEXTJOIN SORT SORTBY UNIQUE TRANSPOSE MMULT SUMPRODUCT NETWORKDAYS NETWORKDAYS.INTL WORKDAY WORKDAY.INTL
			CORREL SLOPE INTERCEPT RSQ FORECAST COVARIANCE.P SUMX2MY2 SUMXMY2 XNPV XIRR GCD LCM`,
		ErrRef: `ROW COLUMN ROWS COLUMNS FILTER CHOOSECOLS CHOOSEROWS`,
		ErrNA:  `MATCH VLOOKUP HLOOKUP LOOKUP XLOOKUP XMATCH`,
	} {
		for _, n := range strings.Fields(names) {
			noAreas[n] = code
		}
	}
}

func nameSet(names string) map[string]bool {
	m := map[string]bool{}
	for _, n := range strings.Fields(names) {
		m[n] = true
	}
	return m
}

// severalAreas answers a call given several areas as one argument, or puts
// each area as an argument of its own for a function that takes them so.
func (c *ctx) severalAreas(s *fnSpec, name string, vals *[]Value) (Value, bool) {
	found, failed := false, false
	for i, v := range *vals {
		found = found || v.Kind == Ref && len(v.Ref.Areas) > 1 && s.kind(i) != aVal && !(oneAsked[name] && isCriterion(name, i))
		failed = failed || v.Kind == Error
	}
	if !found || overAreas[name] {
		return Value{}, false
	}
	unasked := unsupported("what " + name + " gives for several areas at once, such as (A1:A3,C1:C3), is not known")
	if code := noAreas[name]; code != "" && !failed {
		return errv(code), true
	}
	if failed {
		return unasked, true
	}
	switch name {
	case "VSTACK", "HSTACK":
		*vals = eachArea(*vals)
		return Value{}, false
	case "TOCOL", "TOROW":
		// One area after another, each as it is alone.
		out := &Arr{}
		for _, v := range eachArea((*vals)[:1]) {
			x := s.apply(c, append([]Value{v}, (*vals)[1:]...))
			if x.Kind != Array {
				return unasked, true
			}
			out.V = append(out.V, x.Arr.V...)
		}
		if out.Rows, out.Cols = len(out.V), 1; name == "TOROW" {
			out.Rows, out.Cols = 1, len(out.V)
		}
		return arrOf(out), true
	}
	return unasked, true
}

func eachArea(vals []Value) []Value {
	var out []Value
	for _, v := range vals {
		if v.Kind != Ref || len(v.Ref.Areas) < 2 {
			out = append(out, v)
			continue
		}
		for _, a := range v.Ref.Areas {
			out = append(out, Value{Kind: Ref, Ref: &RefV{Sheet: v.Ref.Sheet, Areas: []Area{a}}})
		}
	}
	return out
}

// maxSought is the longest text that MATCH and the like look for, and the
// longest criterion.
const maxSought = 255

// tooLong tells whether a text is longer than Excel looks for: #VALUE!, but
// from XLOOKUP and XMATCH.
func tooLong(v Value) bool {
	return v.Kind == Text && len(v.Str) > maxSought && len16(v.Str) > maxSought
}

// clampInt is a number as a count of rows or columns, however large.
func clampInt(x float64) int {
	return int(math.Max(-1<<31, math.Min(1<<31, x)))
}
