package xlsx

// Settled is the workbook with the results it lacks, as far as there is time to work them
// out, and with the rest left out for good (see State.late): the version a first edit leaves,
// without the edit. It is st itself where nothing is missing, or was left out before. path is
// one of the program's own.
func (st *State) Settled(path string) (*State, error) {
	wb, err := st.Grid()
	if err != nil {
		return nil, err
	}
	if st.late && !moreTime() || !anyPending(wb) {
		return st, nil
	}
	b := Hold(path, st)
	defer b.End()
	var ed interface {
		Save(dryRun bool) error
		Close() error
	}
	if StreamFrom() >= 0 && !needsFull(wb) {
		ed, err = OpenState(path, st)
	} else {
		ed, err = OpenEditor(path, false)
	}
	if err != nil {
		return nil, err
	}
	defer ed.Close()
	if err := ed.Save(false); err != nil {
		return nil, err
	}
	return b.State(), nil
}
