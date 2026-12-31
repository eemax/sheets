package grid

import "sort"

// Deletions indexes disjoint runs of lines taken out from the bottom up.
// Each run is still in the coordinates of the sheet as opened.
type Deletions struct {
	runs    []Run
	through []int // number removed through the end of each run, counting from row 1
}

func Deleted(runs []Run) *Deletions {
	d := &Deletions{runs: runs, through: make([]int, len(runs))}
	n := 0
	for i := len(runs) - 1; i >= 0; i-- {
		n += runs[i].To - runs[i].From + 1
		d.through[i] = n
	}
	return d
}

// Now gives the new position of line r. Where r went, it gives the
// position of the next surviving line and false.
func (d *Deletions) Now(r int) (int, bool) {
	i := sort.Search(len(d.runs), func(i int) bool { return d.runs[i].From <= r })
	if i == len(d.runs) {
		return r, true
	}
	if r <= d.runs[i].To {
		return d.runs[i].To + 1 - d.through[i], false
	}
	return r - d.through[i], true
}

// Then gives the original position of a line still there.
func (d *Deletions) Then(r int) int {
	i := sort.Search(len(d.runs), func(i int) bool { return d.runs[i].To-d.through[i] < r })
	if i == len(d.runs) {
		return r
	}
	return r + d.through[i]
}

// Len is the number of runs.
func (d *Deletions) Len() int { return len(d.runs) }

// Through counts lines deleted up to and including r.
func (d *Deletions) Through(r int) int {
	next, _ := d.Now(r + 1)
	return r + 1 - next
}
