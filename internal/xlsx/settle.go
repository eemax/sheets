package xlsx

import "github.com/eemax/sheets/internal/grid"

// Settled is the workbook with the results it lacks, as far as there is time to work them
// out, and with the rest left out for good (see State.late): the version a first edit leaves,
// without the edit. It is st itself where nothing is missing, or was left out before, and
// where nothing was gained: what cannot be known is no change. path is one of the program's
// own.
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
	now := b.State()
	if now.late == st.late {
		if after, err := now.Grid(); err == nil && !anyGained(wb, after) {
			return st, nil
		}
	}
	return now, nil
}

// anyGained tells whether a cell of now has a result that lacked one before, the sheets and
// cells being the same.
func anyGained(was, now *grid.Workbook) bool {
	if len(was.Sheets) != len(now.Sheets) {
		return true
	}
	for i, sh := range was.Sheets {
		gained := false
		sh.Each(sh.Used(), func(r, col int, c *grid.Cell) {
			if c.Pending && !gained {
				n := now.Sheets[i].At(r, col)
				gained = n == nil || !n.Pending
			}
		})
		if gained {
			return true
		}
	}
	return false
}
