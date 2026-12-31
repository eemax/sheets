package query

import (
	"database/sql/driver"
	"errors"
	"math"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"modernc.org/sqlite"
)

// SQLite takes a text for 0 where it calculates, and for more than any number where it
// compares. In a sheet a text among numbers is "n/a" or "tbd", which is neither. So a query
// is given with these around what may be such a text; a person never sees them (unwrapped).
const (
	// Unary + removes SQLite's column affinity without removing its
	// collation as an identity function would. Tag it for unwrapped.
	asKeyValue = "+/*sheets_key*/"
	asNumber   = "sheets_num"     // an actual number; else NULL
	asLiteral  = "sheets_literal" // quoted number in a numeric test, not a cell
	asDay      = "sheets_day"     // a date or a time; else NULL
	asLeading  = "sheets_lead"    // what CAST finds a number in; else NULL
	wordsLast  = "sheets_last"    // the key before one of a sort: words after numbers and dates
	ours       = "sheets_"        // before round, which is Excel's then
	divided    = "*1.0/"          // 3/4 is 0.75, as in a sheet, and not 0
)

// SQLite already compares numeric keys at full precision and fields
// separately. Sheet columns have the text equality of UNIQUE for all
// comparisons, not just grouping and joins. Unlike SQLite's NOCASE this
// sees the whole text, including what comes after an embedded NUL.
// SQLite's own rules apply: COLLATE BINARY asks for exact spellings;
// trim(name) has no collation unless given one with COLLATE sheets_text.
const sheetCollation = "sheets_text"

func init() {
	sqlite.MustRegisterCollationUtf8(sheetCollation, func(a, b string) int {
		if a == b {
			return 0
		}
		return strings.Compare(engine.UniqueTextKey(a), engine.UniqueTextKey(b))
	})
	one := func(name string, fn func(v driver.Value) driver.Value) {
		sqlite.MustRegisterDeterministicScalarFunction(name, 1, func(_ *sqlite.FunctionContext, args []driver.Value) (driver.Value, error) {
			return fn(args[0]), nil
		})
	}
	one(asNumber, func(v driver.Value) driver.Value {
		if _, ok := v.(string); ok {
			return nil
		}
		return noBlob(v)
	})
	one(asLiteral, func(v driver.Value) driver.Value {
		if s, ok := v.(string); ok {
			return numberIn(s)
		}
		return noBlob(v)
	})
	one(asDay, func(v driver.Value) driver.Value {
		if s, ok := v.(string); ok && isMoment(s) {
			return v
		}
		return nil
	})
	one(asLeading, func(v driver.Value) driver.Value {
		if s, ok := v.(string); ok && numberAt.FindString(strings.TrimLeft(strings.TrimSpace(s), "+-")) == "" {
			return nil
		}
		return noBlob(v)
	})
	sqlite.MustRegisterDeterministicScalarFunction(wordsLast, 3, func(_ *sqlite.FunctionContext, args []driver.Value) (driver.Value, error) {
		switch v := args[0].(type) {
		case nil:
			if args[1] == int64(1) {
				return int64(2), nil
			}
			return int64(-1), nil
		case string:
			if args[2] == int64(0) || !isMoment(v) {
				return int64(1), nil
			}
		}
		return int64(0), nil
	})
	one("abs", func(v driver.Value) driver.Value {
		switch x := v.(type) {
		case int64:
			if x == math.MinInt64 {
				return math.Abs(float64(x))
			}
			return max(x, -x)
		case float64:
			return math.Abs(x)
		}
		return nil
	})
	// SQLite prefers its own round to one that takes any number of arguments.
	sqlite.MustRegisterDeterministicScalarFunction(ours+"round", -1, func(_ *sqlite.FunctionContext, args []driver.Value) (driver.Value, error) {
		if len(args) < 1 || len(args) > 2 {
			return nil, errors.New("wrong number of arguments to function round()")
		}
		x, ok := asFloat(args[0])
		digits := 0.0
		if len(args) > 1 && ok {
			digits, ok = asFloat(args[1])
		}
		if !ok {
			return nil, nil
		}
		if whole, isInt := args[0].(int64); isInt && digits >= 0 {
			return whole, nil
		}
		if r, ok := engine.Round(x, digits); ok {
			return r, nil
		}
		return nil, nil
	})
}

func noBlob(v driver.Value) driver.Value {
	if _, ok := v.([]byte); ok {
		return nil
	}
	return v
}

func asFloat(v driver.Value) (float64, bool) {
	switch x := v.(type) {
	case int64:
		return float64(x), true
	case float64:
		return x, true
	}
	return 0, false
}

// numberIn is the number a text reads as in SQL, or nil.
func numberIn(s string) driver.Value {
	s = strings.TrimSpace(s)
	if digits := strings.TrimLeft(s, "+-"); len(s)-len(digits) > 1 || digits == "" || numberAt.FindString(digits) != digits || strings.ContainsAny(digits, "xX_") {
		return nil
	}
	if n, err := strconv.ParseInt(s, 10, 64); err == nil {
		return n
	}
	if n, err := strconv.ParseFloat(s, 64); err == nil {
		return n
	}
	return nil
}

var setName = regexp.MustCompile(`(?s)\d+/\*sheets_name:(.*?)\*/`)
var ourRound = regexp.MustCompile(`(?i)\b` + ours + `(round)\b`)

// unwrapped has SQL, or what SQLite says of it, as the person wrote it.
func unwrapped(text string) string {
	if strings.Contains(text, setStart) {
		text = strings.ReplaceAll(strings.ReplaceAll(text, setStart, ""), setEnd, "")
		text = setName.ReplaceAllString(text, "$1")
	}
	text = ourRound.ReplaceAllString(strings.ReplaceAll(text, divided, "/"), "$1")
	for _, fn := range []string{wordsLast, asNumber, asLiteral, asKeyValue, asDay, asLeading} {
		for from := 0; ; {
			i := strings.Index(text[from:], fn+"(")
			if i < 0 {
				break
			}
			i += from
			depth, end := 0, -1
			inside := i + len(fn) + 1
			eachToken(text[i:], func(at int, _ string, _ bool, c byte) {
				switch {
				case c == '(':
					depth++
				case c == ')' && end < 0:
					if depth--; depth == 0 {
						end = i + at
					}
				}
			})
			if fn == wordsLast && end >= 0 {
				text = text[:i] + strings.TrimPrefix(text[end+1:], ", ")
			} else if end < 0 {
				text = text[:i] + text[inside:]
			} else {
				text = text[:i] + text[inside:end] + text[end+1:]
			}
			from = i
		}
	}
	return text
}
