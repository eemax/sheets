package fault

import (
	"errors"
	"fmt"
	"strings"
	"testing"
	"time"
)

func boom() { var m map[string]int; m["a"]++ }

func caught(fn func()) (err error) {
	defer Caught(&err)
	fn()
	return nil
}

// A panic is an error of whoever asked, whichever goroutine it was in; without one
// there is none.
func TestCaughtAcrossGoroutines(t *testing.T) {
	defer Loud(false)()
	if err := caught(func() {}); err != nil {
		t.Errorf("nothing went wrong: %v", err)
	}
	ran := 0
	for name, fn := range map[string]func(){
		"here": boom,
		"a group": func() {
			var g Group
			for i := range 4 {
				g.Go("a part", func() {
					if i == 2 {
						boom()
					}
				}, func() { ran++ }) // what has to happen all the same
				g.Wait()
			}
		},
		"a group in a group": func() {
			var g Group
			g.Go("outer", func() {
				var in Group
				in.Go("inner", boom)
				in.Wait()
			})
			g.Wait()
		},
	} {
		err := caught(fn)
		if !Is(err) || !strings.Contains(err.Error(), "nil map") {
			t.Errorf("%s: %v", name, err)
		}
		if !Is(fmt.Errorf("Book.xlsx: %w", err)) {
			t.Errorf("%s: wrapped, it is no fault any more", name)
		}
	}
	if ran != 3 {
		t.Errorf("what follows each part ran %d times of 3, the one that went wrong included", ran)
	}
	if Is(errors.New("refused")) || Is(nil) {
		t.Error("a refusal is no fault")
	}
}

// One nobody waits for is handed on.
func TestGoHandsOn(t *testing.T) {
	defer Loud(false)()
	got := make(chan *Fault, 1)
	Go("beside", boom, func(f *Fault) { got <- f })
	select {
	case f := <-got:
		if f == nil || len(f.Stack) == 0 {
			t.Errorf("handed on without where it was: %v", f)
		}
	case <-time.After(10 * time.Second):
		t.Error("nobody was told")
	}
}

// Meet sees each place as it is come by, and is gone once put back.
func TestMeet(t *testing.T) {
	var met []string
	back := Meet(func(place string) { met = append(met, place) })
	At("one")
	var g Group
	g.Go("two", func() {})
	g.Wait()
	back()
	At("three")
	if fmt.Sprint(met) != "[one two]" {
		t.Errorf("met %v", met)
	}
}
