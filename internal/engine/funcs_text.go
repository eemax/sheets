package engine

import (
	"math"
	"strings"
	"unicode/utf8"

	"golang.org/x/text/encoding/charmap"
)

// textFn makes a function whose arguments are read as text.
func textFn(min, max int, f func(c *ctx, s []string, a []Value) Value) *fnSpec {
	return &fnSpec{min: min, max: max, f: func(c *ctx, a []Value) Value {
		s := make([]string, len(a))
		for i, v := range a {
			if isMissing(v) {
				continue
			}
			t, err := toText(v)
			if err != nil {
				return *err
			}
			s[i] = t
		}
		return f(c, s, a)
	}}
}

func runes(s string) []rune { return []rune(s) }

func init() {
	reg("LEN", textFn(1, 1, func(c *ctx, s []string, a []Value) Value { return num(float64(len16(s[0]))) }))
	reg("LOWER", textFn(1, 1, func(c *ctx, s []string, a []Value) Value { return str(lowerText(s[0])) }))
	reg("UPPER", textFn(1, 1, func(c *ctx, s []string, a []Value) Value { return str(upperText(s[0])) }))
	reg("PROPER", textFn(1, 1, func(c *ctx, s []string, a []Value) Value { return str(properText(s[0])) }))
	reg("TRIM", textFn(1, 1, func(c *ctx, s []string, a []Value) Value {
		return str(strings.Join(strings.FieldsFunc(s[0], func(r rune) bool { return r == ' ' }), " "))
	}))
	// CLEAN takes out the control characters: below 32, and 128 to 159 (not
	// 127): LEN(CLEAN(UNICHAR(129))) is 0.
	reg("CLEAN", textFn(1, 1, func(c *ctx, s []string, a []Value) Value {
		return str(strings.Map(func(r rune) rune {
			if r < 32 || r >= 128 && r < 160 {
				return -1
			}
			return r
		}, s[0]))
	}))
	reg("LEFT", textFn(1, 2, func(c *ctx, s []string, a []Value) Value {
		n, err := numArg(a, 1, 1)
		if err != nil {
			return *err
		}
		if n < 0 {
			return errv(ErrValue)
		}
		r := runes(s[0]) // characters, not units: LEFT("😀b",1) is 😀
		return str(string(r[:int(math.Min(whole(n), float64(len(r))))]))
	}))
	reg("RIGHT", textFn(1, 2, func(c *ctx, s []string, a []Value) Value {
		n, err := numArg(a, 1, 1)
		if err != nil {
			return *err
		}
		if n < 0 {
			return errv(ErrValue)
		}
		r := runes(s[0])
		k := int(math.Min(whole(n), float64(len(r))))
		return str(string(r[len(r)-k:]))
	}))
	reg("MID", textFn(3, 3, func(c *ctx, s []string, a []Value) Value {
		start, err := toNumber(a[1])
		if err != nil {
			return *err
		}
		n, err := toNumber(a[2])
		if err != nil {
			return *err
		}
		// Both must fit 32 bits: MID("abcdef",2,1E+10) is #VALUE!.
		if start < 1 || n < 0 || start >= 1<<31 || n >= 1<<31 {
			return errv(ErrValue)
		}
		i, whole := at16(s[0], int(start)-1)
		j, whole2 := at16(s[0], int(start)-1+int(n))
		if (!whole || !whole2) && int(n) > 0 {
			return halfPair("MID")
		}
		return str(s[0][i:j])
	}))
	reg("REPT", textFn(2, 2, func(c *ctx, s []string, a []Value) Value {
		n, err := toNumber(a[1])
		if err != nil {
			return *err
		}
		if n < 0 || n >= 1<<31 || float64(len16(s[0]))*math.Trunc(n) > maxText {
			return errv(ErrValue)
		}
		if s[0] == "" {
			return str("")
		}
		return str(strings.Repeat(s[0], int(n)))
	}))
	reg("EXACT", textFn(2, 2, func(c *ctx, s []string, a []Value) Value { return boolean(s[0] == s[1]) }))
	// A text above 32,767 characters: CONCATENATE cuts it, as & does; CONCAT
	// and TEXTJOIN give #CALC!; REPT, REPLACE and SUBSTITUTE #VALUE!.
	reg("CONCATENATE", textFn(1, -1, func(c *ctx, s []string, a []Value) Value {
		return fromNumber(cutText(strings.Join(s, ""), "CONCATENATE"), a...)
	}))
	reg("CONCAT", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		var b strings.Builder
		var bad *Value
		var parts []Value // the first few that are not blank
		for _, v := range a {
			c.each(v, func(x Value, _ bool) bool {
				t, err := toText(x)
				if err != nil {
					bad = err
					return false
				}
				if b.Len() <= tooManyBytes { // past it, only an error counts
					b.WriteString(t)
				}
				if t != "" && len(parts) < 4 {
					parts = append(parts, x)
				}
				return true
			})
			if bad != nil {
				return *bad
			}
		}
		return fromNumber(joined(b.String(), ErrCalc), parts...)
	}})
	// TEXTJOIN takes several delimiters in turn, over and over:
	// TEXTJOIN({"-","+"},TRUE,1,2,3,4) is 1-2+3-4. An item it skips uses none.
	reg("TEXTJOIN", &fnSpec{min: 3, max: -1, args: []argKind{aRef, aVal, aRef}, f: func(c *ctx, a []Value) Value {
		var delims []string
		var badDelim *Value
		c.eachValue(a[0], false, func(x Value, _ bool) bool {
			t, err := toText(x)
			c.e.space.reserve(1, 1)
			delims, badDelim = append(delims, t), err
			return err == nil
		})
		if badDelim != nil {
			return *badDelim
		}
		// TEXTJOIN(",",,A1:A5): an empty ignore_empty is TRUE.
		skip := true
		if !isMissing(a[1]) {
			b, err := toBool(a[1])
			if err != nil {
				return *err
			}
			skip = b
		}
		var b strings.Builder
		count := 0
		var bad *Value
		for _, v := range a[2:] {
			c.eachValue(v, skip, func(x Value, _ bool) bool {
				t, err := toText(x)
				if err != nil {
					bad = err
					return false
				}
				if t == "" && skip {
					return true
				}
				// Past the text limit only a later error matters. Do
				// not store the entire range (including its blanks).
				if b.Len() <= tooManyBytes {
					if count > 0 && len(delims) > 0 {
						b.WriteString(delims[(count-1)%len(delims)])
					}
					b.WriteString(t)
					count++
				}
				return true
			})
			if bad != nil {
				return *bad
			}
		}
		return joined(b.String(), ErrCalc)
	}})
	reg("SUBSTITUTE", textFn(3, 4, func(c *ctx, s []string, a []Value) Value {
		text, old, new := s[0], s[1], s[2]
		k := 0
		if len(a) > 3 {
			// The instance is checked first, even where nothing is to be
			// replaced, and TRUE is none: SUBSTITUTE("banana","a","o",TRUE)
			// is #VALUE!.
			n, err := toNumber(a[3])
			if err != nil {
				return *err
			}
			if a[3].Kind == Bool || n < 1 || n >= 1<<31 {
				return errv(ErrValue)
			}
			k = int(whole(n))
		}
		if old == "" {
			return str(text)
		}
		if k == 0 {
			// How long it gets is worked out first: it may be a gigabyte.
			if len16(text)+strings.Count(text, old)*(len16(new)-len16(old)) > maxText {
				return errv(ErrValue)
			}
			return str(strings.ReplaceAll(text, old, new))
		}
		// The kth instance is counted with those that overlap:
		// SUBSTITUTE("aaaa","aa","b",2) is aba.
		_, step := utf8.DecodeRuneInString(old)
		at := -step
		for ; k > 0; k-- {
			from := at + step
			j := strings.Index(text[from:], old)
			if j < 0 {
				return str(text)
			}
			at = from + j
		}
		return joined(text[:at]+new+text[at+len(old):], ErrValue)
	}))
	reg("REPLACE", textFn(4, 4, func(c *ctx, s []string, a []Value) Value {
		start, err := toNumber(a[1])
		if err != nil {
			return *err
		}
		start = math.Floor(start + 0x1p-22) // as whole does
		n, err := toNumber(a[2])
		if err != nil {
			return *err
		}
		// Neither may be above a cell's 32,767 characters.
		if start < 1 || n < 0 || start >= maxText+1 || n >= maxText+1 {
			return errv(ErrValue)
		}
		i, whole := at16(s[0], int(start)-1)
		j, whole2 := at16(s[0], int(start)-1+int(n))
		if !whole || !whole2 {
			return halfPair("REPLACE")
		}
		return joined(s[0][:i]+s[3]+s[0][j:], ErrValue)
	}))
	// FIND and SEARCH count and compare UTF-16 units, so a ? of SEARCH is
	// one of an emoji's two: SEARCH("a??b","a😀b") is 1.
	find := func(insensitive bool) *fnSpec {
		return textFn(2, 3, func(c *ctx, s []string, a []Value) Value {
			start, err := numArg(a, 2, 1)
			if err != nil {
				return *err
			}
			start = whole(start)
			pat, text := s[0], s[1]
			if insensitive {
				if tooLong(a[0]) {
					return errv(ErrValue)
				}
				pat = dropTildes(pat)
				pat, text = strings.ToLower(pat), strings.ToLower(text)
			}
			pat, text = asUnits(pat), asUnits(text)
			n := utf8.RuneCountInString(text)
			// FIND may start just past the end, SEARCH may not:
			// FIND("","abc",4) is 4, SEARCH("","abc",4) is #VALUE!.
			last := n + 1
			if insensitive {
				last = n
			}
			if start < 1 || start > float64(last) {
				return errv(ErrValue)
			}
			from := int(start) - 1
			if pat == "" {
				return num(float64(from + 1))
			}
			rest := text
			for i := 0; i < from; i++ {
				_, k := utf8.DecodeRuneInString(rest)
				rest = rest[k:]
			}
			if insensitive && strings.ContainsAny(pat, "*?~") {
				if i := wildOf(pat).find([]rune(rest)); i >= 0 {
					return num(float64(from + i + 1))
				}
				return errv(ErrValue)
			}
			if k := strings.Index(rest, pat); k >= 0 {
				return num(float64(from + utf8.RuneCountInString(rest[:k]) + 1))
			}
			return errv(ErrValue)
		})
	}
	reg("FIND", find(false))
	reg("SEARCH", find(true))
	reg("VALUE", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		switch v := a[0]; v.Kind {
		case Number:
			return v
		case Empty:
			return num(0)
		case Text:
			n, ok, dependent := valueText(v.Str)
			switch {
			case dependent:
				return languageDependent(v.Str)
			case ok:
				return num(n)
			}
			return errv(ErrValue)
		case Error:
			return v
		}
		return errv(ErrValue)
	}})
	reg("NUMBERVALUE", textFn(1, 3, func(c *ctx, s []string, a []Value) Value {
		dec, err := textArg(a, 1, ".")
		if err != nil {
			return *err
		}
		group, err := textArg(a, 2, ",")
		if err != nil {
			return *err
		}
		return numberValue(s[0], dec, group)
	}))
	reg("TEXT", &fnSpec{min: 2, max: 2, f: func(c *ctx, a []Value) Value {
		code, err := toText(a[1])
		if err != nil {
			return *err
		}
		number := func(n float64) Value { return textOfNumber(n, code, c.e.Date1904) }
		switch v := a[0]; v.Kind {
		case Error:
			return v
		case Text:
			n, ok, dependent := valueText(v.Str)
			switch {
			case dependent:
				return languageDependent(v.Str)
			case ok:
				return number(n)
			}
			return textOfText(v.Str, code)
		case Bool:
			s, _ := toText(v)
			return textOfText(s, code)
		}
		n, _ := toNumber(a[0])
		return number(n)
	}})
	reg("FIXED", &fnSpec{min: 1, max: 3, f: func(c *ctx, a []Value) Value {
		x, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		d, err := numArg(a, 1, 2)
		if err != nil {
			return *err
		}
		d = math.Copysign(whole(math.Abs(d)), d) // as ROUND's digits
		noCommas, err := boolArg(a, 2, false)
		if err != nil {
			return *err
		}
		return fixedText(x, d, !noCommas)
	}})
	reg("DOLLAR", &fnSpec{min: 1, max: 2, f: func(c *ctx, a []Value) Value {
		x, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		d, err := numArg(a, 1, 2)
		if err != nil {
			return *err
		}
		_ = x
		_ = d
		// The currency symbol and where it stands come from Excel's language.
		return unsupported("DOLLAR's currency symbol and its place depend on Excel's language setting")
	}})
	reg("CHAR", fn1(func(x float64) Value {
		x = whole(x)
		n := int(x)
		if x < 1 || x >= 256 {
			return errv(ErrValue)
		}
		r := charmap.Windows1252.DecodeByte(byte(n))
		return str(string(r))
	}))
	reg("UNICHAR", fn1(func(x float64) Value {
		n := int(x)
		if x < 1 || x >= 0x110000 {
			return errv(ErrValue)
		}
		if !character(rune(n)) {
			return errv(ErrNA)
		}
		return str(string(rune(n)))
	}))
	reg("CODE", textFn(1, 1, func(c *ctx, s []string, a []Value) Value {
		if s[0] == "" {
			return errv(ErrValue)
		}
		r, _ := utf8.DecodeRuneInString(s[0])
		if b, ok := charmap.Windows1252.EncodeRune(r); ok {
			return num(float64(b))
		}
		return num(63)
	}))
	reg("UNICODE", textFn(1, 1, func(c *ctx, s []string, a []Value) Value {
		if s[0] == "" {
			return errv(ErrValue)
		}
		r, _ := utf8.DecodeRuneInString(s[0])
		return num(float64(r))
	}))
	reg("TEXTBEFORE", textBeside(false))
	reg("TEXTAFTER", textBeside(true))
	reg("TEXTSPLIT", &fnSpec{min: 2, max: 6, args: []argKind{aVal, aRef, aRef, aVal, aVal, aRef}, f: textSplit})
}

// cutText is a joined text, cut after 32,767 characters.
func cutText(s, by string) Value {
	at, whole := at16(s, maxText)
	if !whole {
		return halfPair(by)
	}
	return str(s[:at])
}

// fixedText is FIXED: a number in its 15 digits, rounded, with commas or
// not. FIXED(1,128) is #VALUE!, and so is a text over 255 characters.
func fixedText(x, decimals float64, group bool) Value {
	d := math.Trunc(decimals)
	if d > maxDecimals {
		return errv(ErrValue)
	}
	whole, frac := decimalOf(x).round(int(math.Max(d, -400)))
	zero := strings.Trim(whole+frac, "0") == ""
	if whole == "" {
		whole = "0"
	}
	var b strings.Builder
	if x < 0 && !zero {
		b.WriteByte('-')
	}
	fillWhole(&b, []fmtTok{{kind: '0', ch: '0'}}, whole, group)
	if frac != "" {
		b.WriteString("." + frac)
	}
	if b.Len() > maxShown {
		return errv(ErrValue)
	}
	return str(b.String())
}
