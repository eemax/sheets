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

// A Stands is why a change cannot be taken out, or put back: another stands on
// it. Taking that one out too (its number is Change) is the way on.
type Stands struct {
	Change int   // among History.Changes, the one that could not be made again
	Err    error // why
}

func (e *Stands) Error() string { return e.Err.Error() }
func (e *Stands) Unwrap() error { return e.Err }

// Without is the history as if some of its changes had not been made; those
// after them are made again, about the same cells. That takes about as long as
// they took, so a program does it beside where they are many. Where it cannot be
// told, or is refused, the error is a *Stands. A number is that of Changes.
func (h *History) Without(changes ...int) (*History, error) { return h.turned(changes, false) }

// With puts changes back that were taken out.
func (h *History) With(changes ...int) (*History, error) { return h.turned(changes, true) }

func (h *History) turned(changes []int, in bool) (*History, error) {
	on := h.on()
	for _, i := range changes {
		if i < 0 || i >= len(on) {
			return nil, fmt.Errorf("the history has no change %d", i)
		}
		on[i] = in
	}
	if slices.Equal(on, h.on()) {
		return h, nil
	}
	return h.of(on)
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
						return nil, &Stands{i, err}
					}
					run = again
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
	return &History{h.first, h.steps, runs}, nil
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
func (h *History) MarshalJSON() ([]byte, error) {
	out := storedHistory{First: h.first.holds(), Steps: []storedStep{}, In: bits(h.runs), Now: h.Now().holds()}
	for _, s := range h.steps {
		var step storedStep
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

// OpenHistory has a history back that was written down as JSON. first is the
// workbook it begins at. Every change is made once more, which takes as long as
// they took together: a program shows the workbook it saved at once, and lets
// this go on beside it. It is refused where the workbook is another one, or where
// the changes come to something else than they did, as after an update of this
// package.
func OpenHistory(first *Workbook, data []byte) (*History, error) {
	var in storedHistory
	if err := json.Unmarshal(data, &in); err != nil {
		return nil, fmt.Errorf("the history cannot be read: %w", err)
	}
	if first.holds() != in.First {
		return nil, errors.New("the history is of another workbook: what it begins at holds something else")
	}
	h := NewHistory(first)
	among := func(s string) error {
		if len(s) != len(h.runs) || strings.Trim(s, "01") != "" {
			return errors.New("the history cannot be read: it does not say which changes are in")
		}
		on := make([]bool, len(s))
		for i := range s {
			on[i] = s[i] == '1'
		}
		if slices.Equal(on, h.on()) {
			return nil
		}
		to, err := h.of(on)
		if err == nil {
			h = to
		}
		return err
	}
	for i, s := range in.Steps {
		if err := among(cmp.Or(s.Among, strings.Repeat("1", i))); err != nil {
			return nil, err
		}
		cmds := make([]Command, len(s.Commands))
		for k, c := range s.Commands {
			cmds[k] = Command(c)
		}
		c, err := h.Now().Run(cmds...)
		if err != nil {
			return nil, fmt.Errorf("change %d is not made any more: %w", i, err)
		}
		if h, err = h.Then(c); err != nil {
			return nil, err
		}
	}
	if err := among(in.In); err != nil {
		return nil, err
	}
	if h.Now().holds() != in.Now {
		return nil, errors.New("the changes come to something else than they did when the history was written down")
	}
	return h, nil
}

// holds is a mark of what the cells hold: values typed, and formulas without
// what they come to, which may be another thing tomorrow.
func (w *Workbook) holds() string {
	sum := sha256.New()
	wb, err := w.grid()
	if err != nil {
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
