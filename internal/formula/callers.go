package formula

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Call is a function called in a formula, upper case, without its storage prefix.
type Call struct {
	Name string
	// Args are its arguments as far as they are written out, references aside.
	Args []string
	// Within are the functions called inside it, at any depth.
	Within map[string]bool
}

// CalledUse is a reference and the calls it stands in, the outermost first; none
// for one beside operators alone.
type CalledUse struct {
	RefUse
	In []*Call
}

// RefCalls lists the references of a formula as RefUses does, each with the calls
// around it: in SUM(A1:A9)-ROWS(A1:A9) the first is read by SUM.
func RefCalls(f string) []CalledUse {
	ps := tokenize(f)
	uses := refUses(ps)
	var out []CalledUse
	var open []*Call // nil for a parenthesis or an array's brace
	word := ""
	quote := byte(0)
	calls := func() (in []*Call) {
		for _, c := range open {
			if c != nil {
				in = append(in, c)
			}
		}
		return in
	}
	write := func(b byte) {
		if n := len(open); n > 0 && open[n-1] != nil {
			args := open[n-1].Args
			args[len(args)-1] += string(b)
		}
	}
	for i, p := range ps {
		if len(uses) > 0 && uses[0].at == i {
			out = append(out, CalledUse{uses[0].RefUse, calls()})
			uses = uses[1:]
		}
		if p.isRef {
			word = ""
			write('#') // a reference, whatever it holds: no constant
			continue
		}
		for k := 0; k < len(p.text); k++ {
			b := p.text[k]
			if quote != 0 {
				if b == quote {
					quote = 0
				}
				write(b)
				continue
			}
			switch b {
			case '"', '\'':
				quote, word = b, ""
			case '(':
				if word == "" {
					open = append(open, nil)
					continue
				}
				c := &Call{Name: strings.ToUpper(bare(strings.TrimPrefix(word, "@"))), Args: []string{""}, Within: map[string]bool{}}
				for _, o := range calls() {
					o.Within[c.Name] = true
				}
				open, word = append(open, c), ""
				continue
			case '{':
				open, word = append(open, nil), ""
				continue
			case ')', '}':
				if len(open) > 0 {
					open = open[:len(open)-1]
				}
				word = ""
				continue
			case ',':
				word = ""
				if n := len(open); n > 0 && open[n-1] != nil {
					open[n-1].Args = append(open[n-1].Args, "")
				}
				continue
			}
			write(b)
			if b == '_' || b == '.' || b >= '0' && b <= '9' || b >= 'A' && b <= 'Z' || b >= 'a' && b <= 'z' || b >= 0x80 {
				word += string(b)
			} else {
				word = ""
			}
		}
	}
	return out
}

// useAt is a use, and which of the formula's parts it starts at.
type useAt struct {
	at int
	RefUse
}

// RefUses lists the references a formula writes, outside strings, table
// references and names. External references are left out.
func RefUses(f string) []RefUse {
	var out []RefUse
	for _, u := range refUses(tokenize(f)) {
		out = append(out, u.RefUse)
	}
	return out
}

// NameToCells puts a name's reference where a formula on sheet home uses it.
func NameToCells(f, home string, n grid.DefinedName, mine NameIn) string {
	return RenameName(f, home, n.Name, strings.TrimPrefix(n.Ref, "="), mine)
}
