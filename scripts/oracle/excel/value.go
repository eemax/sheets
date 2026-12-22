// Package excel asks real Excel what a workbook's formulas give, and keeps
// its answers: a reader of the files Excel saves, a writer of the workbooks
// it is asked about, a client of Graph's workbook API, a driver of desktop
// Excel, and the text format the answers are recorded in.
//
// It shares no code with sheets' own reader and writer, which it helps to
// check, but for the names of functions and the prefixes files store them
// with (internal/formula).
package excel

import (
	"encoding/json"
	"fmt"
	"math"
	"strconv"
	"strings"
)

// Kind is the type of a value.
type Kind uint8

const (
	Blank Kind = iota
	Number
	Text
	Bool
	Error
)

// Value is what a cell shows, or one element of what a formula gives.
type Value struct {
	Kind Kind
	Num  float64
	Str  string // Text's, or the error's code
	Bool bool
}

func Num(n float64) Value  { return Value{Kind: Number, Num: n} }
func Str(s string) Value   { return Value{Kind: Text, Str: s} }
func Boolean(b bool) Value { return Value{Kind: Bool, Bool: b} }
func Err(code string) Value {
	return Value{Kind: Error, Str: code}
}

// String writes a value as the answers are recorded: a number in the fewest
// digits that read back the same, a text quoted, an error's code.
func (v Value) String() string {
	switch v.Kind {
	case Number:
		return strconv.FormatFloat(v.Num, 'G', -1, 64)
	case Text:
		return strconv.Quote(v.Str)
	case Bool:
		return strings.ToUpper(strconv.FormatBool(v.Bool))
	case Error:
		return v.Str
	}
	return "blank"
}

// ParseValue reads what String writes.
func ParseValue(s string) (Value, error) {
	switch {
	case s == "blank":
		return Value{}, nil
	case s == "TRUE" || s == "FALSE":
		return Boolean(s == "TRUE"), nil
	case strings.HasPrefix(s, "#"):
		return Err(s), nil
	case strings.HasPrefix(s, `"`):
		t, err := strconv.Unquote(s)
		return Str(t), err
	}
	n, err := strconv.ParseFloat(s, 64)
	return Num(n), err
}

// Match says how two values compare.
type Match uint8

const (
	Differs Match = iota
	Same          // equal; numbers at 15 significant digits, all Excel shows
	Close         // numbers no further apart than Tolerance, not the same at 15 digits
)

// Tolerance is how far apart, relative to the larger, two numbers may be
// and still agree: floating-point arithmetic done in another order.
const Tolerance = 1e-12

// Compare compares two values: errors as errors, texts exactly (case
// too), numbers at 15 significant digits or within Tolerance.
func Compare(a, b Value) Match {
	if a.Kind != b.Kind {
		return Differs
	}
	ok := false
	switch a.Kind {
	case Blank:
		ok = true
	case Text, Error:
		ok = a.Str == b.Str
	case Bool:
		ok = a.Bool == b.Bool
	case Number:
		if a.Num == b.Num || fmt.Sprintf("%.14e", a.Num) == fmt.Sprintf("%.14e", b.Num) {
			return Same
		}
		if math.Abs(a.Num-b.Num) <= Tolerance*math.Max(math.Abs(a.Num), math.Abs(b.Num)) {
			return Close
		}
	}
	if ok {
		return Same
	}
	return Differs
}

// Grid is a formula's whole result, row by row: one value, or a spill.
type Grid [][]Value

// One is a result of a single value.
func One(v Value) Grid { return Grid{{v}} }

// String writes a single value as itself, and a spill as {1,2;3,4}.
func (g Grid) String() string {
	if len(g) == 1 && len(g[0]) == 1 {
		return g[0][0].String()
	}
	var b strings.Builder
	b.WriteByte('{')
	for i, row := range g {
		if i > 0 {
			b.WriteByte(';')
		}
		for j, v := range row {
			if j > 0 {
				b.WriteByte(',')
			}
			b.WriteString(v.String())
		}
	}
	b.WriteByte('}')
	return b.String()
}

// ParseGrid reads what Grid's String writes.
func ParseGrid(s string) (Grid, error) {
	if !strings.HasPrefix(s, "{") {
		v, err := ParseValue(s)
		return One(v), err
	}
	if !strings.HasSuffix(s, "}") {
		return nil, fmt.Errorf("a spill with no end: %s", s)
	}
	g := Grid{nil}
	for s = s[1 : len(s)-1]; ; {
		n := strings.IndexAny(s, ",;")
		if strings.HasPrefix(s, `"`) {
			q, err := strconv.QuotedPrefix(s)
			if err != nil {
				return nil, err
			}
			n = len(q)
		}
		if n < 0 {
			n = len(s)
		}
		v, err := ParseValue(s[:n])
		if err != nil {
			return nil, err
		}
		g[len(g)-1] = append(g[len(g)-1], v)
		if n == len(s) {
			return g, nil
		}
		if s[n] == ';' {
			g = append(g, nil)
		}
		s = s[n+1:]
	}
}

// CompareGrids compares two results: their size, then each value.
func CompareGrids(a, b Grid) Match {
	if len(a) != len(b) {
		return Differs
	}
	m := Same
	for i := range a {
		if len(a[i]) != len(b[i]) {
			return Differs
		}
		for j := range a[i] {
			switch Compare(a[i][j], b[i][j]) {
			case Differs:
				return Differs
			case Close:
				m = Close
			}
		}
	}
	return m
}

// MarshalJSON writes a value as JSON has it, and an error as {"error": code}.
func (v Value) MarshalJSON() ([]byte, error) {
	switch v.Kind {
	case Number:
		return json.Marshal(v.Num)
	case Text:
		return json.Marshal(v.Str)
	case Bool:
		return json.Marshal(v.Bool)
	case Error:
		return json.Marshal(map[string]string{"error": v.Str})
	}
	return []byte("null"), nil
}

// UnmarshalJSON reads what MarshalJSON writes.
func (v *Value) UnmarshalJSON(b []byte) error {
	var x any
	if err := json.Unmarshal(b, &x); err != nil {
		return err
	}
	switch x := x.(type) {
	case float64:
		*v = Num(x)
	case string:
		*v = Str(x)
	case bool:
		*v = Boolean(x)
	case map[string]any:
		code, _ := x["error"].(string)
		*v = Err(code)
	default:
		*v = Value{}
	}
	return nil
}
