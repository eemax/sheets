// Package sheets keeps a workbook (.xlsx or .csv) open in a program, and does
// to it everything the command line does to a file, with the same words, the
// same answers and the same refusals.
//
//	book, err := sheets.Open("Costs.xlsx", data)
//	change, err := book.Run(sheets.Cmd("set", "Costs!B4", "12.50"))
//	for _, c := range change.Cells() {
//		fmt.Println(c.Place, c.Before, "→", c.After)
//	}
//	book = change.After
//
// An error is a refusal, something wrong with the file, or a fault of this package's own:
// Faulted tells the last from the others, and gives what a log needs to mend it. An answer
// that has no error to give is told of by Workbook.Fault.
//
// # The words
//
// Said is what a command answered, as the command line prints it. Way tells where
// every cell went, from one version of the workbook to another. Again makes a
// change once more on another version, about the same cells. Along is a way on,
// once the same change was made at both its ends. Seen is what a cell looks like
// on the screen, conditional formats and all.
//
// # One workbook, many versions
//
// A Workbook is a workbook as it is at one moment, and never changes: Run gives
// the next one beside it. So going back is keeping the one before, trying
// something is running it and dropping the result, and any number of goroutines
// can read a workbook while another is being made from it. Versions share what
// is alike in them; one after a typed cell costs little more than the cell.
//
// There is no file on disk, and nothing to close.
//
// # A large workbook
//
// Open returns once all is read. Begin returns at once and reads on: the names of the
// sheets are there, some milliseconds later the look of one (First) and its first rows
// (Cells), and whatever else is asked waits for what it needs and no more. What is not
// read yet is never given as empty: Has tells whether an area is there, and Wait waits
// for the end and tells a fault in the file.
//
//	book, err := sheets.Begin("Products.xlsx", data)
//	view, err := book.First(book.Sheets()[0])  // draw it, with Cells
//	err = book.Wait()                          // and then View, which has the rest
//
// Of a workbook a program holds, memory has its file's bytes, a parsed cell of 48 bytes
// for each (texts and rows that are alike once), and which look each has. Versions
// share all rows that are alike in them. The six used last are kept whole; of an
// older one what can be worked out again goes, and one the program lets go is gone.
// Questions keep the columns asked about last, 20 MB at most for all versions together, or
// one column where that is larger.
//
// # Questions
//
// Filter, Choices and Order tell what the commands filter and sort would do, and
// change nothing: which rows a filter shows, what its button offers, in which order
// a sort puts them (Filter.Order: those a filter shows). They read the words the commands
// read and are judged by the same code, so a program shows a person's own filter without
// one of its own, and has it for all with Run and the same words. Filters gives the
// filters the file has, in those words.
//
// Functions lists the functions formulas are worked out with, and their arguments, for
// a program that helps while one is typed. Why tells why the result of a cell is not
// known, and which cell that comes from.
//
// Query asks several workbooks together, in SQL, each by the name it is given.
//
// # What takes long
//
// Any of it can be ended: Within runs calls of this package until a context is done, and
// gives ErrEnded then. WithTime gives formulas more time than the usual limit, or less, and
// WithProgress tells how many are worked out. What there was no time for has no result,
// which Cell.Unknown and Why say, and is not tried again until it is asked for so.
//
//	ctx, cancel := context.WithTimeout(ctx, 30*time.Second)
//	defer cancel()
//	change, err := sheets.Within(ctx, func() (*sheets.Change, error) { return book.Run(cmds...) })
//
// # A CSV file
//
// A .csv file goes on being written the way it is: separator, decimal comma, quotes,
// encoding and byte mark, line ends. A row no command touched stays as it is to the
// byte, wherever it went, and so do the values left alone in one that was. What the
// file's encoding has no letter for is refused, and named. CSV gives the fields
// as written, and the decimal convention. AsLike writes a workbook
// that was made of such a file the way the file is.
//
// # A history
//
// A History is a workbook and the changes made to it, any of which can be taken
// out and put back, whatever came after: Without(3), With(3). Those after it are
// made again for the same cells, each formula led cell by cell, or it is refused
// with all the changes that stand on it, and the reason for each.
//
// After a restart a program has its workbook back from the file it saved, at
// once. The history comes back beside it where the program kept two things: the
// file the history begins at, and the History as JSON, which holds the commands.
// OpenHistory makes them once more, and takes as long as they took. Where one comes
// to something else than it did, as it may after an update of this package, those
// before it are kept, and it says which one and why.
//
// # Commands
//
// Run takes the commands of `sheets do`, without the file: sheets --help lists
// them, and Cmd("agent-docs") gives the guide. Several in one Run are one
// change: all of them, or none.
//
// No command touches the disk. The files one names come with it (Command.Files),
// and those it writes come with its answer (Said.Files). What an answer suggests
// to do comes as commands too (Said.Fixes, Change.ToFinish).
//
// # Where things went
//
// Change.Way tells where every cell went, so that whatever a program ties to a
// cell can follow it, forward and back and over many changes.
//
// # What is on the screen
//
// Workbook.Cell and Cells give what cells hold, and View what is needed to draw a
// sheet: sizes, freezes, looks, and what conditional formats paint over them.
// Pivots gives the areas owned by pivot tables and checks their stored figures.
package sheets

import (
	"errors"
	"fmt"
	"strings"
	"sync"
	"sync/atomic"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A Workbook is a workbook as it is at one moment. It never changes, and is
// safe for use by several goroutines.
type Workbook struct {
	name, kind string
	state      *xlsx.State    // nil: no file yet
	pivotBase  *grid.Workbook // the source cells as opened, only for files with pivot tables
	values     struct {
		marking sync.Mutex
		mark    string // what holds gives, once it did
		faults  faults
		sync.Mutex
		reading *atomic.Bool // of a .csv file Begin gave
		csv     *grid.Workbook
		err     error // that of reading it
		tries   fault.Tries
		worked  *grid.Workbook // with the results worked out that the file lacks
		recent  *xlsx.Recent   // of questions; the versions share it
		marked  *lastMarked    // of marks: the versions share it too
	}
}

// Open reads a workbook from the bytes of its file. name is what the file is
// called: it tells the format (.xlsx, .csv and their kin), and commands that name
// their file say it. The bytes are kept, not copied: leave them as they are.
// It returns once all of the workbook is read, and an error where anything in it is
// at fault; Begin does not wait.
func Open(name string, data []byte) (*Workbook, error) {
	w, err := New(name)
	if err != nil {
		return nil, err
	}
	w.state = xlsx.NewState(data)
	w.state.Follow(nil)
	if _, err := w.grid(); err != nil {
		return nil, fmt.Errorf("%s: %w", w.name, err)
	}
	return w, nil
}

// New is a workbook with nothing in it yet, as a file that does not exist: the
// first command that writes makes it.
func New(name string) (*Workbook, error) {
	if i := strings.LastIndexAny(name, `/\`); i >= 0 {
		name = name[i+1:]
	}
	if name == "" {
		return nil, errors.New("a workbook needs a name, like Costs.xlsx")
	}
	kind, err := book.FormatOf(name)
	if err != nil {
		return nil, err
	}
	return &Workbook{name: name, kind: kind}, nil
}

// Name is what the workbook's file is called.
func (w *Workbook) Name() string { return w.name }

// Bytes gives the workbook's file, for saving. After a typed cell it is written
// when first asked for; so an error says that it could not be.
func (w *Workbook) Bytes() (file []byte, err error) {
	defer w.caught(&err)
	return w.state.Data()
}

// As is the workbook in another format, as `sheets convert` writes it, under the
// name given: Costs.csv has the first sheet's values, or with "--sheet", "Net"
// those of another. said is what the command answers: what it wrote, and left out.
// A CSV file as another CSV file stays as it is written; see AsLike for a workbook.
func (w *Workbook) As(name string, flags ...string) (as *Workbook, said string, err error) {
	return w.as(name, cli.HeldStep{Args: append([]string{"convert", name}, flags...)})
}

// as is the workbook a convert command makes, by its name. How a CSV file is
// written goes along: the file alone may hold too little to tell it by.
func (w *Workbook) as(name string, convert cli.HeldStep) (as *Workbook, said string, err error) {
	defer w.caught(&err)
	// As creates a separate version even when it has the same name.
	// Put the result in the command's output map, leaving w untouched.
	if name == w.name {
		convert.Args = append(convert.Args, "--replace")
	}
	r, err := cli.RunHeld(w.name, w.state, []cli.HeldStep{convert})
	c, err := w.changed(r, []Command{{Words: convert.Args, Files: convert.Files}}, err)
	if err != nil {
		return nil, "", err
	}
	as, err = New(name)
	if err != nil {
		return nil, "", err
	}
	as.state = xlsx.NewState(r.Made[0][name])
	as.state.SetManner(r.Ways[0][name])
	as.state.Follow(nil)
	if _, err := as.grid(); err != nil {
		return nil, "", fmt.Errorf("%s: %w", as.name, err)
	}
	return as, c.Said[0].Text, nil
}

// AsLike is the workbook's values as a CSV file, under the name of another and
// written the way that one is: separator, decimal comma, quoting, encoding, line
// breaks. Rows and values the other holds too are written as they stand there. So
// a program that made a workbook of a CSV file, to have formulas and looks in it,
// writes the file again with only what changed. flags and said are as in As.
//
// A .csv file a program holds as such needs none of this: its Bytes are so after
// every Run.
func (w *Workbook) AsLike(csv *Workbook, flags ...string) (as *Workbook, said string, err error) {
	data, err := csv.Bytes()
	if err != nil {
		return nil, "", err
	}
	like := "like " + csv.name
	return w.as(csv.name, cli.HeldStep{
		Args:  append([]string{"convert", csv.name, "--like", like}, flags...),
		Files: map[string][]byte{like: data},
		Ways:  map[string]any{like: csv.state.Manner()},
	})
}

// Ready works out ahead of time what a first typed cell needs to know of the
// workbook (which formulas read which cells). Run does it by itself; a program
// that has just opened a large workbook can have it done beside.
func (w *Workbook) Ready() {
	defer w.met(nil)
	if w.state != nil && w.kind == "xlsx" {
		w.state.Warm()
	}
}

// Settle is the workbook with the results its formulas lack, for one just opened: a file
// another program wrote may hold none. It works them out within the time WithTime gives, 15
// seconds without, and leaves the rest out for good, as a Run does: there a cell is Unknown at
// once for who asks, and no question begins on it anew while others wait. The results are
// in its file too, as they are after any Run. It is w itself where nothing is missing, or no
// result could be had (a function that asks a server), and w stays as it is.
//
//	book, err := sheets.Open("Costs.xlsx", data)
//	...
//	ctx := sheets.WithTime(context.Background(), 2*time.Second)
//	book, err = sheets.Within(ctx, book.Settle)
//
// Given time a second time it tries again what was left out, with what is known by then.
func (w *Workbook) Settle() (settled *Workbook, err error) {
	defer w.caught(&err)
	after, err := cli.SettleHeld(w.name, w.state)
	if err != nil {
		return nil, err
	}
	if after == w.state {
		return w, nil
	}
	return w.nextVersion(after)
}

// A Command is one command of the command line, without "sheets" and the file.
type Command struct {
	Words []string
	// Input is what the command reads from standard input, for those given
	// "-": rows to append, a script.
	Input string
	// JSON asks for the answer as JSON, as --json does.
	JSON bool
	// Files are those the command names beside the workbook, by the name it uses:
	// a version to compare with (diff, check --against), rows (write -i), a
	// script. A command never reads the disk, nor writes to it: see Said.Files.
	Files map[string][]byte
}

// Cmd is a command given by its words: Cmd("set", "Costs!B4", "12.50"). Each is
// one word whatever is in it; nothing is quoted.
func Cmd(words ...string) Command { return Command{Words: words} }

// String writes the command as a line of a script, which Parse reads back.
func (c Command) String() string { return cli.StepLine(cli.HeldStep{Args: c.Words, Input: c.input()}) }

func (c Command) input() []byte {
	if c.Input == "" {
		return nil
	}
	return []byte(c.Input)
}

// Parse reads a script of commands, one to a line, as `sheets do` does.
func Parse(script string) (cmds []Command, err error) {
	defer fault.Caught(&err)
	steps, err := cli.ParseSteps(script)
	if err != nil {
		return nil, err
	}
	out := make([]Command, len(steps))
	for i, s := range steps {
		out[i] = Command{Words: s.Args, Input: string(s.Input)}
	}
	return out, nil
}

// An Err is a command that was refused, or failed. Nothing was changed.
type Err struct {
	Index   int // of the command, among those run
	Command Command
	Err     error // what the command line says
}

func (e *Err) Error() string { return e.Err.Error() }
func (e *Err) Unwrap() error { return e.Err }

// Run runs commands, one after the other, as one change: when one is refused
// none of them is made, and the error is an *Err. The workbook itself stays as
// it is; the one they leave is the Change's After.
func (w *Workbook) Run(cmds ...Command) (c *Change, err error) {
	defer w.caught(&err)
	r, err := cli.RunHeld(w.name, w.state, stepsOf(cmds))
	return w.changed(r, cmds, err)
}

func stepsOf(cmds []Command) []cli.HeldStep {
	steps := make([]cli.HeldStep, len(cmds))
	for i, c := range cmds {
		steps[i] = cli.HeldStep{Args: c.Words, Input: c.input(), JSON: c.JSON, Files: c.Files}
	}
	return steps
}

func (w *Workbook) changed(r *cli.HeldRun, cmds []Command, err error) (*Change, error) {
	if err != nil {
		var at *cli.StepError
		if errors.As(err, &at) {
			return nil, &Err{at.Step, cmds[at.Step], at.Err}
		}
		return nil, err
	}
	c := &Change{Before: w, After: w, Note: r.Note, run: r}
	for i, s := range r.Steps {
		cmd := Command{Words: s.Args, Input: string(s.Input), JSON: s.JSON, Files: s.Files}
		c.Commands = append(c.Commands, cmd)
		c.Said = append(c.Said, Said{string(r.Said[i]), r.Failed[i], r.Made[i], fixes(r.Offers[i])})
	}
	if r.After != w.state {
		if c.After, err = w.nextVersion(r.After); err != nil {
			return nil, err
		}
		w.values.Lock()
		if w.values.recent == nil {
			w.values.recent = &xlsx.Recent{}
		}
		if w.values.marked == nil {
			w.values.marked = &lastMarked{}
		}
		c.After.values.recent, c.After.values.marked = w.values.recent, w.values.marked
		w.values.Unlock()
	}
	// A program can attach a place to an empty cell. The file may
	// be unchanged even though later edits depend on its new row.
	if r.Applied {
		c.Way = wayOf(r.Went)
	}
	return c, nil
}
