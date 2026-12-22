package xlsx

// CannotDo is why sheets does not do what was asked, for a person to read: an
// app shows Why alone, and the command line names the command that helps too.
type CannotDo struct {
	Why string
	Try string // sheets commands that make it possible, "" for none
}

func (r *CannotDo) Error() string {
	if r.Try == "" {
		return r.Why
	}
	return r.Why + " (" + r.Try + ")"
}
