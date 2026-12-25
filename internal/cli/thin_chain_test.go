package cli

import (
	"bytes"
	"cmp"
	"fmt"
	"math/rand/v2"
	"os"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// chainForms are the forms of every command there is (see sightForms), and more of those
// done with a hand, as a program gives them: without the name of the file.
func chainForms(t *testing.T) (all [][]HeldStep) {
	t.Helper()
	add := func(form string) {
		var steps []HeldStep
		for _, one := range strings.Split(form, "; ") {
			args, err := words.Texts(one)
			if err != nil {
				t.Fatal(err)
			}
			for i, a := range args {
				if a == "B" {
					args = slices.Delete(args, i, i+1)
					break
				}
			}
			s := HeldStep{Args: args}
			if in, ok := sightInput[one]; ok {
				s.Input = []byte(in)
			}
			steps = append(steps, s)
		}
		all = append(all, steps)
	}
	for _, c := range Commands() {
		for _, form := range sightForms[c.Name] {
			add(form)
		}
		if form := sightExempt[c.Name][0]; form != "" && c.Name != "diff" {
			add(form)
		}
	}
	for _, form := range []string{
		"rows insert B Data!2:4", "rows insert B Data!1", "rows insert B Calc!2", "rows delete B Data!2:3", "rows delete B Calc!3", "rows delete B Data!9:12",
		"cols insert B Data!B", "cols insert B Data!A:B", "cols delete B Data!A", "cols delete B Data!C", "cols delete B Calc!B",
		"clear B Data!C:C", "clear B Data!A3:C4", "copy B Data!C:C Data!H:H", "copy B Data!A2:C3 Data!A20", "copy B Calc!A1:B3 Calc!D5",
		"move B Data!C:C Data!H:H", "move B Data!A2:C3 Data!D20", "move B Data!A2:B3 Calc!F9", "move B Calc!A1:A3 Calc!E1",
		"style B Data!C:C bold", "style B Data!2:2 fill=yellow", "style B Data!C4 border=all", "style B Data!C3 format=0.00%", "style B Calc!A:A fill=none",
		"view B Data --hide C:C", "view B Data --show 1:9", "view B Data --hide 4:5", "view B Calc --gridlines off", "view B Calc --zoom 80",
		"set B Data!C4 12.345678901234567", "set B Data!C4 '=SUM(C2:C3)'", "set B Data!A30 far", "set B Data!C4 ''", "set B Calc!D1 '=Data!C4*2'",
	} {
		add(form)
	}
	add("chart add B Deals --x Name --y Units --type line --at Calc!H20")
	for _, form := range []string{"Data!A1:F9 C:desc", "Data!B2:C9 C", "Deals Units:desc", "Deals!A2:C6 B", "Away!A1:C6 A:desc", "Calc!D5:E9 D"} {
		add("sort B " + form)
	}
	return all
}

// chainBook is the book of sightForms, with formulas that read it.
func chainBook(t *testing.T, how string) *xlsx.State {
	t.Helper()
	st := xlsx.NewState(sightBook(t, how))
	for _, args := range [][]string{
		{"set", "Calc!A1", "=SUM(Data!C2:C9)", "Calc!A2", "=Data!C3*2", "Calc!A3", "=SUM(Deals[Units])", "Calc!B1", "=A1+Data!B3", "Calc!B2", "=IF(Data!C5>3,\"a\",\"b\")", "Calc!B3", "=COUNTA(Data!A:A)"},
		{"set", "Data!F2", "=C2*2", "Data!F3", "=C3*2", "Data!F4", "=C4+F3", "Data!F5", "=SUM(C$2:C5)"},
		{"name", "Data!C2:C6", "Some"},
		{"set", "Calc!C1", "=SUM(Some)"},
		{"chart", "add", "Data!A1:C9", "--x", "Name", "--y", "Units", "--type", "bar", "--at", "Calc!H2", "--title", "Units by name", "--focus", "n7"},
	} {
		r, _, err := runOn("a.xlsx", st, []HeldStep{{Args: args}}, nil, runKind{again: true})
		if err != nil {
			t.Fatal(args, err)
		}
		st = r.After
	}
	data, err := st.Data()
	if err != nil {
		t.Fatal(err)
	}
	return xlsx.NewState(data)
}

// TestThinChains does random acts one after the other on a held workbook, any there are,
// and asks at random for its file, its cells or its looks, and takes steps back. What it
// comes to each time is what the same commands make of the file one by one; and no
// version is changed by the acts done on it. SEED=n ROUNDS=n for others.
func TestThinChains(t *testing.T) {
	seed, _ := strconv.ParseUint(cmp.Or(os.Getenv("SEED"), "1"), 10, 64)
	rounds, _ := strconv.Atoi(cmp.Or(os.Getenv("ROUNDS"), "24"))
	if raceSlow > 1 {
		rounds = min(rounds, 6)
	}
	// Files are written ahead all the while, beside the acts.
	was := xlsx.WriteAfter.Swap(int64(time.Millisecond))
	t.Cleanup(func() { xlsx.WriteAfter.Store(was) })
	forms := chainForms(t)
	if only := os.Getenv("ACTS"); only != "" {
		forms = slices.DeleteFunc(forms, func(f []HeldStep) bool { return !strings.Contains(StepLine(f[len(f)-1]), only) })
	}
	books := []*xlsx.State{chainBook(t, "filter"), chainBook(t, "by hand"), chainBook(t, "folded")}
	var mu sync.Mutex
	var acts, thin int
	t.Cleanup(func() { t.Logf("%d acts, %d left without their file", acts, thin) })
	type version struct {
		held, file *xlsx.State
	}
	for round := range rounds {
		t.Run(fmt.Sprint(round), func(t *testing.T) {
			t.Parallel()
			r := rand.New(rand.NewPCG(seed, uint64(round)))
			first := books[round%len(books)]
			data, err := first.Data()
			if err != nil {
				t.Fatal(err)
			}
			line := []version{{xlsx.NewState(data), xlsx.NewState(data)}}
			var said []string
			for range 8 {
				at := &line[len(line)-1]
				if len(line) > 1 && r.IntN(5) == 0 {
					line = line[:len(line)-1-r.IntN(len(line)-1)]
					said = append(said, fmt.Sprintf("(back to %d)", len(line)-1))
					at = &line[len(line)-1]
				}
				steps := forms[r.IntN(len(forms))]
				for range r.IntN(2) {
					steps = slices.Concat(steps, forms[r.IntN(len(forms))])
				}
				if len(steps) > 1 && r.IntN(2) == 0 && !slices.ContainsFunc(steps, func(s HeldStep) bool { return len(s.Input)+len(s.Files) > 0 || s.JSON }) {
					all := []string{"do"} // in one command, which leaves versions of its own on the way
					for _, s := range steps {
						all = append(all, StepLine(s))
					}
					steps = []HeldStep{{Args: all}}
				}
				for _, s := range steps {
					said = append(said, StepLine(s))
				}
				a, err1 := RunHeld("a.xlsx", at.held, steps)
				b, _, err2 := runOn("a.xlsx", at.file, steps, nil, runKind{again: true})
				if fmt.Sprint(err1) != fmt.Sprint(err2) {
					t.Fatalf("%s\nheld: %v\non the file: %v", strings.Join(said, "\n"), err1, err2)
				}
				if err1 != nil {
					said = append(said, "(refused)")
					continue
				}
				if !slices.EqualFunc(a.Said, b.Said, sameSaid) {
					t.Fatalf("%s\nheld it says %q\non the file %q", strings.Join(said, "\n"), a.Said, b.Said)
				}
				if (a.After == at.held) != (b.After == at.file) {
					t.Fatalf("%s\nonly one changed anything", strings.Join(said, "\n"))
				}
				mu.Lock()
				acts++
				if a.After.Unwritten() {
					thin++
				}
				mu.Unlock()
				if a.After == at.held {
					continue
				}
				line = append(line, version{a.After, b.After})
				switch v := &line[r.IntN(len(line))]; r.IntN(6) {
				case 0:
					chainFile(t, v.held, v.file, said)
				case 1:
					_, err = v.held.Sight()
				case 2:
					_, err = v.held.Grid()
				}
				if err != nil {
					t.Fatalf("%s\n%v", strings.Join(said, "\n"), err)
				}
				// The next one goes on from the bytes, as the command line does.
				data, err := b.After.Data()
				if err != nil {
					t.Fatal(err)
				}
				line[len(line)-1].file = xlsx.NewState(data)
			}
			for i, v := range line {
				chainFile(t, v.held, v.file, append(slices.Clone(said), fmt.Sprintf("(version %d)", i)))
			}
		})
	}
}

// sameSaid compares what a command said held and on a file. How large its file is `info` knows
// of a version held only once it is written, which here is done beside the acts, sooner or later.
func sameSaid(held, file []byte) bool {
	if unwritten := []byte("· not written yet ·"); bytes.Contains(held, unwritten) {
		file = sizeOfFile.ReplaceAll(file, unwritten)
	}
	return bytes.Equal(held, file)
}

var sizeOfFile = regexp.MustCompile(`· [\d.,]+ (?:B|KB|MB) ·`)

func chainFile(t *testing.T, held, file *xlsx.State, said []string) {
	t.Helper()
	a, err1 := held.Data()
	b, err2 := file.Data()
	if err := cmp.Or(err1, err2); err != nil {
		t.Fatalf("%s\n%v", strings.Join(said, "\n"), err)
	}
	if err := xlsxtest.SameSpelledOut(b, a); err != nil {
		t.Fatalf("%s\nthe files: %v", strings.Join(said, "\n"), err)
	}
	if err := held.AsWritten(); err != nil {
		t.Fatalf("%s\n%v", strings.Join(said, "\n"), err)
	}
}

// An act does not wait for the file of the version it is done on, being written.
func TestActWhileWriting(t *testing.T) {
	st := chainBook(t, "by hand")
	first := HeldStep{Args: []string{"view", "Data", "--zoom", "80"}}
	run, by, err := runOn("a.xlsx", st, []HeldStep{first}, nil, runKind{thin: true})
	if err != nil || by.Why() != "" {
		t.Fatal(err, by.Why())
	}
	begun, goOn := make(chan bool), make(chan bool)
	run.After.Again(func(file bool) (*xlsx.State, error) {
		close(begun)
		<-goOn
		again, _, err := runOn("a.xlsx", st, []HeldStep{first}, nil, runKind{again: true})
		return again.After, err
	})
	var file []byte
	done := make(chan error)
	go func() {
		var err error
		file, err = run.After.Data()
		done <- err
	}()
	<-begun
	next := make(chan error)
	go func() {
		r, err := RunHeld("a.xlsx", run.After, []HeldStep{{Args: []string{"rows", "insert", "Data!4"}}})
		if err == nil && !r.After.Unwritten() {
			err = fmt.Errorf("it was made of the file")
		}
		next <- err
	}()
	select {
	case err := <-next:
		if err != nil {
			t.Error(err)
		}
	case <-time.After(time.Minute):
		t.Error("the act waits for the file")
	}
	close(goOn)
	if err := <-done; err != nil || len(file) == 0 {
		t.Error("the file:", err)
	}
}
