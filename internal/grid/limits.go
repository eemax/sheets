package grid

import "fmt"

// Units counts characters as Excel counts towards its limits: UTF-16
// code units, two for a character outside the basic multilingual plane.
func Units(s string) int {
	n := 0
	for _, r := range s {
		n++
		if r > 0xffff {
			n++
		}
	}
	return n
}

// EntryLimit is a refusal to add something that will not fit. The command
// names the file; the part that knows what was too much says how to fix it.
type EntryLimit struct{ error }

func (e EntryLimit) Unwrap() error { return e.error }

func Limitf(format string, args ...any) error {
	return EntryLimit{fmt.Errorf(format, args...)}
}
