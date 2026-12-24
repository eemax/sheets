package xlsx

import "iter"

// heldCells are the cells of a block by their offset from its first, in lists by row:
// a block is a whole column at times.
type heldCells struct {
	rows  [][]*taken
	n     int
	made  []taken  // cells to come, some at a time
	lists []*taken // and rows'
}

func (h *heldCells) at(k [2]int) *taken {
	if h == nil || k[0] < 0 || k[0] >= len(h.rows) || k[1] < 0 || k[1] >= len(h.rows[k[0]]) {
		return nil
	}
	return h.rows[k[0]][k[1]]
}

// make gives the cell there, a new one where there is none.
func (h *heldCells) make(k [2]int) *taken {
	if t := h.at(k); t != nil {
		return t
	}
	if len(h.made) == 0 {
		h.made = make([]taken, min(max(h.n, 1), 256))
	}
	t := &h.made[0]
	h.made = h.made[1:]
	h.put(k, t)
	return t
}

func (h *heldCells) put(k [2]int, t *taken) {
	for len(h.rows) <= k[0] {
		h.rows = append(h.rows, nil)
	}
	row := h.rows[k[0]]
	if len(row) <= k[1] {
		n := max(k[1]+1, min(2*len(row), k[1]+16))
		if len(h.lists) < n {
			h.lists = make([]*taken, max(n, min(4*h.n, 1024)))
		}
		now := h.lists[:n:n]
		h.lists = h.lists[n:]
		copy(now, row)
		row = now
		h.rows[k[0]] = row
	}
	if row[k[1]] == nil {
		h.n++
	}
	row[k[1]] = t
}

func (h *heldCells) drop(k [2]int) {
	if h.at(k) != nil {
		h.rows[k[0]][k[1]] = nil
		h.n--
	}
}

func (h *heldCells) len() int { return h.n }

// all gives them by row, then column: what is done cell by cell is done in the same
// order on every run, so the same edit saves the same file.
func (h *heldCells) all() iter.Seq2[[2]int, *taken] {
	return func(yield func([2]int, *taken) bool) {
		for r, row := range h.rows {
			for c, t := range row {
				if t != nil && !yield([2]int{r, c}, t) {
					return
				}
			}
		}
	}
}
