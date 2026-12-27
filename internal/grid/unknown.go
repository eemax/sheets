package grid

// UnknownCells is a refusal caused by missing values. A caller that catches
// it (a script can) has learned something that depends on unknown cells.
type UnknownCells struct {
	Sheet string
	Cells []string
	Err   error
}

func (e *UnknownCells) Error() string { return e.Err.Error() }
func (e *UnknownCells) Unwrap() error { return e.Err }
