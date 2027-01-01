package formula

import (
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Excel's limits on a formula. Those for one that is entered are what Excel states; those for
// one a file holds are what desktop Excel was seen to open (16.118), and some are wider: a
// text of 1,000 characters opens, and can only not be entered again.
const (
	mostTyped  = 8192  // characters of a formula, its = included
	mostStored = 8192  // characters of one in a file, where the = is not written
	mostLevels = 64    // calls in each other
	mostText   = 255   // characters of a text in quotes
	mostLoaded = 4095  // of one in a file: 4,096 do not open
	mostArgs   = 255   // arguments of a call
	mostBytes  = 16384 // of a formula as Excel keeps it in memory
)

// Enterable says which of Excel's limits a formula goes over that someone enters: nil for
// none. One that is in the workbook already may go over them, and is moved and copied as it is.
func Enterable(f string) error {
	f = strings.TrimPrefix(strings.TrimSpace(f), "=")
	if n := width(f) + 1; n > mostTyped {
		return overLimit{grid.Limitf("it has %d characters, and %d is the most Excel takes: split the formula over cells", n, mostTyped)}
	}
	if len(f) < mostLevels*2 { // too short for any of them
		return nil
	}
	levels, deepest := []bool{}, 0 // the open parentheses: whether each is a call's
	calls := 0
	for i := 0; i < len(f); {
		switch c := f[i]; {
		case c == '"':
			j := skipQuoted(f, i, c)
			text := strings.ReplaceAll(strings.TrimSuffix(f[i+1:max(j, i+1)], `"`), `""`, `"`)
			if n := width(text); n > mostText {
				return overLimit{grid.Limitf("the text %q… has %d characters, and %d is the most a text in a formula may have: join shorter ones with &, or put it in a cell", string([]rune(text)[:12]), n, mostText)}
			}
			i = j
			continue
		case c == '\'':
			i = skipQuoted(f, i, c)
			continue
		case c == '[':
			if i = closeBracket(f, i); i < 0 {
				return nil
			}
			continue
		case c == '(':
			call := i > 0 && (isWordChar(f[i-1]) || f[i-1] == ')')
			if levels = append(levels, call); call {
				calls++
				deepest = max(deepest, calls)
			}
		case c == ')' && len(levels) > 0:
			if levels[len(levels)-1] {
				calls--
			}
			levels = levels[:len(levels)-1]
		}
		i++
	}
	if deepest > mostLevels {
		return overLimit{grid.Limitf("its functions stand %d deep in each other, and %d is the most Excel takes: a lookup table, IFS or SWITCH says the same flat", deepest, mostLevels)}
	}
	return nil
}

// overLimit is one of Excel's limits that a formula goes over.
type overLimit struct{ error }

func (e overLimit) Unwrap() error { return e.error }

// width is how many characters Excel counts in a text.
func width(s string) int {
	for i := range len(s) {
		if s[i] >= 0x80 {
			return grid.Units(s)
		}
	}
	return len(s)
}

// tooLarge says why Excel opens no file with a formula this long, stored without what marks
// newer functions.
func tooLarge(f string) error {
	if len(f) <= mostStored/3 {
		return nil // no formula this short holds as much as Excel takes
	}
	plain := f
	for _, mark := range []string{"_xlfn.", "_xlws.", xlpm, "_xleta."} {
		plain = strings.ReplaceAll(plain, mark, "")
	}
	if n := width(plain); n > mostStored {
		return grid.Limitf("it has %d characters, and %d is the most Excel takes: split the formula over cells", n+1, mostStored+1)
	}
	for i := 0; i < len(plain); { // a text; one that names a sheet has less
		if c := plain[i]; c != '"' && c != '\'' {
			i++
			continue
		}
		j := skipQuoted(plain, i, plain[i])
		if j-i > mostLoaded && plain[i] == '"' {
			if n := width(strings.ReplaceAll(strings.TrimSuffix(plain[i+1:j], `"`), `""`, `"`)); n > mostLoaded {
				return fmt.Errorf("a text in it has %d characters, and %d is the most Excel opens", n, mostLoaded)
			}
		}
		i = max(j, i+1)
	}
	if n := storedBytes(plain); n > mostBytes {
		return grid.Limitf("it holds too much: %d bytes as Excel keeps it, and %d is the most (some 2,000 references): split the formula over cells", n, mostBytes)
	}
	return nil
}

// storedBytes is the least a formula takes as Excel keeps it: 7 bytes for a cell, 13 for a
// range, one for what joins them. 2,048 cells added up open, and one more does not;
// 1,170 ranges, and one more does not. What was not asked counts for nothing.
func storedBytes(f string) int {
	n := 0
	toks := lex(f)
	word := func(i int) bool { return i >= 0 && i < len(toks) && toks[i].word && !toks[i].call }
	for i, t := range toks {
		switch {
		case t.text == ":" && word(i-1) && word(i+1):
			n -= 1 // two cells and what joins them, 15, are one range of 13, counted below as two of 7
		case word(i) && isCellWord(t.text):
			n += 7
		case !t.word && len(t.text) == 1 && strings.Contains("+-*/^&=<>", t.text):
			n++
		}
	}
	return n
}

// isCellWord tells whether a word is the address of one cell, by its shape.
func isCellWord(w string) bool {
	w = strings.TrimPrefix(w, "$")
	k := 0
	for k < len(w) && (w[k]|0x20) >= 'a' && (w[k]|0x20) <= 'z' {
		k++
	}
	if k == 0 || k > 3 {
		return false
	}
	w = strings.TrimPrefix(w[k:], "$")
	return w != "" && len(w) <= 7 && strings.Trim(w, "0123456789") == ""
}
