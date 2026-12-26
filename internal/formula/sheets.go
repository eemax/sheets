package formula

import "strings"

// SheetsNamed lists the sheets of this workbook a formula names, once each and as it
// writes them: before a cell, a range or a name, and at the ends of several (Jan:Mar!B2).
func SheetsNamed(f string) []string {
	if !strings.Contains(f, "!") {
		return nil
	}
	var out []string
	add := func(name string) {
		if name == "" {
			return
		}
		for _, n := range out {
			if strings.EqualFold(n, name) {
				return
			}
		}
		out = append(out, name)
	}
	d := DepsOf(strings.ReplaceAll(f, "#REF!", "")) // a sheet deleted has no name any more
	for _, r := range d.Refs {
		add(r.Sheet)
	}
	for _, s := range d.Spans {
		add(s.First)
		add(s.Last)
	}
	for _, n := range d.Scoped {
		add(n.Sheet)
	}
	return out
}
