package sheets

import (
	"github.com/eemax/sheets/internal/engine"
)

// A Function is a function a formula may call and sheets works out.
type Function struct {
	Name string // SUMIFS
	// Forms are the ways it is called, the usual one first: more than one for
	// AGGREGATE, INDEX and LOOKUP.
	Forms [][]Arg
}

// An Arg is an argument of a function, by the name Excel shows while one is typed.
type Arg struct {
	Name     string // sum_range
	Optional bool   // it may be left out
	// Repeats: it goes on as often as one likes, together with those beside it that
	// do: after criteria_range1, criteria1 come criteria_range2, criteria2.
	Repeats bool
}

// String is the function as Excel shows it: "VLOOKUP(lookup_value, table_array,
// col_index_num, [range_lookup])", by the usual form.
func (f Function) String() string {
	if len(f.Forms) == 0 {
		return f.Name + "()"
	}
	return f.Form(0)
}

// Form is one of its Forms, written as String writes the first.
func (f Function) Form(i int) string {
	args := make([]engine.Arg, len(f.Forms[i]))
	for n, a := range f.Forms[i] {
		args[n] = engine.Arg(a)
	}
	return engine.Written(f.Name, args)
}

// Functions lists the functions sheets works out, by name: all it has, from the
// very list formulas are worked out by. A formula that calls another is kept as it
// is, and its result is unknown (Cell.Unknown, Workbook.Why).
func Functions() []Function {
	names := engine.Functions()
	out := make([]Function, len(names))
	for i, name := range names {
		out[i].Name = name
		for _, form := range engine.Signatures(name) {
			args := make([]Arg, len(form))
			for n, a := range form {
				args[n] = Arg(a)
			}
			out[i].Forms = append(out[i].Forms, args)
		}
	}
	return out
}
