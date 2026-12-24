package sheets

import (
	"cmp"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A History is a workbook and the changes made to it since, any of which can be
// taken out and put back, wherever it stands among the others. Like a Workbook
// it never changes: each of its methods gives another one beside it, and undo is
// keeping the one before.
//
//	h := sheets.NewHistory(book)
//	change, err := h.Now().Run(sheets.Cmd("sort", "Costs", "Price"))
//	h, err = h.Then(change)
//	...
//	h, err = h.Without(3) // as if the fourth change had never been made
//	h, err = h.With(3)    // and as it was
//
// What is left does not depend on the order in which changes were taken out and
// put back, only on which are in: every change is led from how it was first made
// (see Change.Again), never from what became of it since.
//
// A History is written down as JSON, and OpenHistory has it back.
type History struct {
	first *Workbook
	steps []*firstMade
	runs  []*Change // each step as it is here; nil: taken out
}

// firstMade is a change as it was first made.
type firstMade struct {
	change *Change
	among  []*Change // the steps before it, as they were then
}

// NewHistory begins one, at a workbook.
func NewHistory(w *Workbook) *History { return &History{first: w} }

// Now is the workbook that the changes left.
func (h *History) Now() *Workbook {
	for _, c := range slices.Backward(h.runs) {
		if c != nil {
			return c.After
		}
	}
	return h.first
}

// Changes are all of them, in the order they were made, each as it is here: one
// that was led to other cells says so in its Commands. Those taken out are nil.
func (h *History) Changes() []*Change { return slices.Clone(h.runs) }

// Then is the history with one more change, which was made on Now.
func (h *History) Then(c *Change) (*History, error) {
	if c.Before != h.Now() {
		return nil, errors.New("the change was made on another version than the history's last")
	}
	runs := slices.Clip(h.runs)
	return &History{h.first, append(slices.Clip(h.steps), &firstMade{c, runs}), append(runs, c)}, nil
}

// A Stands is why a change cannot be taken out, or put back: others stand on it.
// Taking those out too is the way on, and Rest is where it leads: a program names
// them all in one question, and has the answer to a yes already.
type Stands struct {
	Change int   // among History.Changes, the first that could not be made again
	Err    error // why
	// All are those that could not, that first one among them, in their order: each
	// with the ones before it out.
	All []Standing
	// Rest is the history with what was asked for done and All of them out.
	Rest *History
}

// A Standing is a change that stands on others, and why.
type Standing struct {
	Change int // among History.Changes
	Err    error
}

func (e *Stands) Error() string { return e.Err.Error() }
func (e *Stands) Unwrap() error { return e.Err }

// Without is the history as if some of its changes had not been made; those
// after them are made again, about the same cells. That takes about as long as
// they took, so a program does it beside where they are many. Where some cannot be
// told, or are refused, the error is a *Stands, which names them all. A number is
// that of Changes.
func (h *History) Without(changes ...int) (*History, error) { return h.turned(changes, false) }

// With puts changes back that were taken out.
func (h *History) With(changes ...int) (*History, error) { return h.turned(changes, true) }

func (h *History) turned(changes []int, in bool) (to *History, err error) {
	defer h.first.caught(&err)
	on := h.on()
	for _, i := range changes {
		if i < 0 || i >= len(on) {
			return nil, fmt.Errorf("the history has no change %d", i)
		}
		on[i] = in
	}
	return h.set(on)
}

func (h *History) on() []bool {
	on := make([]bool, len(h.runs))
	for i, c := range h.runs {
		on[i] = c != nil
	}
	return on
}

// of is the history with some of its changes in. Each is led from the version it
// was first made on to the one it is made on here, by a way that goes along step
// by step from where the two parted.
func (h *History) of(on []bool) (*History, error) {
	// Those later steps that were first made after the same ones up to here, and
	// the way from there to here.
	type world struct {
		steps []int
		way   Way
		alike bool // nothing was different yet
	}
	worlds := []*world{{alike: true}}
	for i := range h.steps {
		worlds[0].steps = append(worlds[0].steps, i)
	}
	runs := make([]*Change, 0, len(on))
	now := h.first
	var all []Standing
	for i, step := range h.steps {
		var run *Change
		var parted []*world
		for _, w := range worlds {
			if k := slices.Index(w.steps, i); k >= 0 {
				w.steps = slices.Delete(w.steps, k, k+1)
				switch {
				case !on[i]:
				case w.alike:
					run = step.change
				default:
					again, err := step.change.Again(now, w.way)
					if err != nil {
						all = append(all, Standing{i, err})
					} else {
						run = again
					}
				}
			}
		}
		if run != nil {
			now = run.After
		}
		for _, w := range worlds {
			// Those that had this step alike stay together.
			var ran []*Change
			by := map[*Change][]int{}
			for _, j := range w.steps {
				c := h.steps[j].among[i]
				if _, ok := by[c]; !ok {
					ran = append(ran, c)
				}
				by[c] = append(by[c], j)
			}
			for _, c := range ran {
				next := &world{steps: by[c], way: w.way, alike: w.alike && c == run}
				switch {
				case next.alike || c == nil && run == nil:
				case c == nil:
					next.way = w.way.Then(run.Way)
				case run == nil:
					next.way = c.Way.Back().Then(w.way)
				default:
					next.way = w.way.Along(c.Way, run.Way)
				}
				parted = append(parted, next)
			}
		}
		worlds = parted
		runs = append(runs, run)
	}
	out := &History{h.first, h.steps, runs}
	if len(all) > 0 {
		return nil, &Stands{all[0].Change, all[0].Err, all, out}
	}
	return out, nil
}

// WayTo tells where every cell of Now stands in another history's Now: one of
// the same workbook, with other changes in it.
func (h *History) WayTo(other *History) Way {
	var way Way
	i := 0
	for ; i < min(len(h.steps), len(other.steps)) && h.steps[i] == other.steps[i]; i++ {
		switch a, b := h.runs[i], other.runs[i]; {
		case a == b:
			if a != nil && !way.still() {
				way = way.Along(a.Way, b.Way)
			}
		case a == nil:
			way = way.Then(b.Way)
		case b == nil:
			way = a.Way.Back().Then(way)
		default:
			way = way.Along(a.Way, b.Way)
		}
	}
	for _, c := range h.runs[i:] {
		if c != nil {
			way = c.Way.Back().Then(way)
		}
	}
	for _, c := range other.runs[i:] {
		if c != nil {
			way = way.Then(c.Way)
		}
	}
	return way
}

// The JSON of a History: what was run, not what it made.
type storedHistory struct {
	First string       `json:"first"` // what the workbook holds that it begins at
	Steps []storedStep `json:"steps"`
	In    string       `json:"in"`  // 1 for each step that is in, 0 for one taken out
	Now   string       `json:"now"` // what the last one holds
}

type storedStep struct {
	Commands []storedCommand `json:"commands"`
	// Among are the steps it was first made after, as In has them; left out where
	// they are all of those before it.
	Among string `json:"among,omitempty"`
	// First is what the workbook held after it when it was first made, and Here what
	// it held in the history written down, where that is another.
	First string `json:"first,omitempty"`
	Here  string `json:"here,omitempty"`
}

type storedCommand struct {
	Words []string          `json:"words"`
	Input string            `json:"input,omitempty"`
	JSON  bool              `json:"json,omitempty"`
	Files map[string][]byte `json:"files,omitempty"`
}

func bits(on []*Change) string {
	var b strings.Builder
	for _, c := range on {
		if c != nil {
			b.WriteByte('1')
		} else {
			b.WriteByte('0')
		}
	}
	return b.String()
}

// MarshalJSON writes down the commands of every change, those taken out too, and
// which are in. It does not hold the workbook the history begins at, which a
// program keeps beside it as its file (Workbook.Bytes).
//
// The first time goes through every cell of every version, for the marks OpenHistory
// checks them by: 0.2 to 0.4 s for a few changes to 45,000 formulas. After that only
// new versions are gone through, 30 ms each there. A program that writes its history
// down after every edit does it beside its other work: a History never changes, and
// several goroutines may use it at once.
func (h *History) MarshalJSON() (b []byte, err error) {
	defer h.first.caught(&err)
	out := storedHistory{First: h.first.holds(), Steps: []storedStep{}, In: bits(h.runs), Now: h.Now().holds()}
	for i, s := range h.steps {
		step := storedStep{First: s.change.After.holds()}
		if run := h.runs[i]; run != nil && run != s.change {
			step.Here = run.After.holds()
		}
		for _, c := range s.change.Commands {
			step.Commands = append(step.Commands, storedCommand(c))
		}
		if b := bits(s.among); strings.Contains(b, "0") {
			step.Among = b
		}
		out.Steps = append(out.Steps, step)
	}
	return json.Marshal(out)
}

// A Stopped is why OpenHistory has only part of a history back: a change comes to
// something else than it did, or is not made any more, as after an update of this
// package.
type Stopped struct {
	Change int   // the first that is not there, by its number in the history written down
	Err    error // why
}

func (e *Stopped) Error() string {
	return fmt.Sprintf("the history is back up to change %d, which %v", e.Change, e.Err)
}
func (e *Stopped) Unwrap() error { return e.Err }

var errOther = errors.New("comes to something else than it did when the history was written down")

// OpenHistory has a history back that was written down as JSON. first is the
// workbook it begins at. Every change is made once more, which takes as long as
// they took together: a program shows the workbook it saved at once, and lets
// this go on beside it.
//
// Where a change does not come to what it did, the changes before it still hold:
// they are given back as a History, with an error that is a *Stopped and says where
// it ends and why. Its Now is then the workbook as it was before that change, and not
// the one the program saved, which stays what it is: from there a NewHistory goes on.
// Any other error, as where first is not the workbook it began at, comes without a
// History.
func OpenHistory(first *Workbook, data []byte) (h *History, err error) {
	defer first.caught(&err)
	var in storedHistory
	if err := json.Unmarshal(data, &in); err != nil {
		return nil, fmt.Errorf("the history cannot be read: %w", err)
	}
	if first.holds() != in.First {
		return nil, errors.New("the history is of another workbook: what it begins at holds something else")
	}
	bits := func(s string, n int) ([]bool, error) {
		if len(s) != n || strings.Trim(s, "01") != "" {
			return nil, errors.New("the history cannot be read: it does not say which changes are in")
		}
		on := make([]bool, n)
		for i := range s {
			on[i] = s[i] == '1'
		}
		return on, nil
	}
	among := make([][]bool, len(in.Steps))
	for i, s := range in.Steps {
		var err error
		if among[i], err = bits(cmp.Or(s.Among, strings.Repeat("1", i)), i); err != nil {
			return nil, err
		}
	}
	last, err := bits(in.In, len(in.Steps))
	if err != nil {
		return nil, err
	}

	h = NewHistory(first)
	var stopped *Stopped
	stop := func(i int, err error) {
		var on *Stands
		if errors.As(err, &on) {
			i, err = on.Change, on.Err
		}
		if err != errOther {
			err = fmt.Errorf("is not made any more: %w", err)
		}
		if stopped == nil || i < stopped.Change {
			stopped = &Stopped{i, err}
		}
	}
	for i, s := range in.Steps {
		at, err := h.set(among[i])
		if err != nil {
			stop(i, err)
			break
		}
		cmds := make([]Command, len(s.Commands))
		for k, c := range s.Commands {
			cmds[k] = Command(c)
		}
		c, err := at.Now().Run(cmds...)
		if err == nil && s.First != "" && c.After.holds() != s.First {
			err = errOther
		}
		if err != nil {
			stop(i, err)
			break
		}
		if h, err = at.Then(c); err != nil {
			return nil, err
		}
	}
	// As many of them as are there, those in that were: at most up to the first that
	// comes to something else there.
	for n := len(h.steps); ; n = stopped.Change {
		h = &History{h.first, h.steps[:n:n], h.runs[:n:n]}
		out, err := h.set(last[:n])
		if err != nil {
			stop(n, err)
			continue
		}
		for i, run := range out.runs {
			if want := cmp.Or(in.Steps[i].Here, in.Steps[i].First); run != nil && want != "" && run.After.holds() != want {
				stop(i, errOther)
				break
			}
		}
		switch {
		case stopped != nil && stopped.Change < n:
			continue
		case stopped != nil:
			return out, stopped
		case out.Now().holds() != in.Now: // of before each change had its mark
			return nil, errors.New("the changes come to something else than they did when the history was written down")
		}
		return out, nil
	}
}

// set is the history with these changes in and the others out.
func (h *History) set(on []bool) (*History, error) {
	if slices.Equal(on, h.on()) {
		return h, nil
	}
	return h.of(on)
}

// holds is a mark of what the cells hold: values typed, and formulas without
// what they come to, which may be another thing tomorrow.
func (w *Workbook) holds() string {
	w.values.marking.Lock()
	defer w.values.marking.Unlock()
	if w.values.mark == "" {
		w.values.mark = w.markOf()
	}
	return w.values.mark
}

func (w *Workbook) markOf() string {
	sum := sha256.New()
	wb, err := w.grid()
	if err != nil {
		must(err)
		return ""
	}
	for _, sheet := range w.Sheets() {
		fmt.Fprintf(sum, "%q\n", sheet)
		var filled []grid.Range // by the formula in their first cell
		if sh := wb.Sheet(sheet); sh != nil {
			filled = sh.Arrays
		}
		for p, c := range w.Cells(w.Used(sheet)) {
			switch {
			case c.Formula != "":
				fmt.Fprintf(sum, "%d %d %q\n", p.Row, p.Col, c.Formula)
			case !slices.ContainsFunc(filled, func(r grid.Range) bool { return r.Contains(p.Row, p.Col) }):
				fmt.Fprintf(sum, "%d %d %v %q\n", p.Row, p.Col, c.Kind, c.String())
			}
		}
	}
	return hex.EncodeToString(sum.Sum(nil))
}
