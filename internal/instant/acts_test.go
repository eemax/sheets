package main

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/cli"
)

// changesNothing are acts that find nothing to do on these books, and refused those
// sheets does not do there: they stand in the table as that.
var (
	changesNothing = []string{"check --fix"}
	refused        = map[string][]string{"rich": {"clear a column", "move 20 x 4", "move a column"}} // of an Excel table
)

// Every act does on a small book what it is there for, so that a measure of it is one.
func TestActs(t *testing.T) {
	const rows = 200
	for _, kind := range []string{"plain", "rich"} {
		data, err := bookOf(kind, rows)
		if err != nil {
			t.Fatal(kind, err)
		}
		book, err := drawn(kind+".xlsx", data)
		if err != nil {
			t.Fatal(kind, err)
		}
		for _, a := range acts {
			if a.kind != "" && a.kind != kind || a.way == "file" {
				continue
			}
			on := book
			if a.first != "" {
				if on, err = prepared(book, a, kind, rows); err != nil {
					t.Errorf("%s, %s: making ready: %v", kind, a.name, err)
					continue
				}
			}
			cmds, err := a.commands(kind, rows)
			if err != nil {
				t.Errorf("%s, %s: %v", kind, a.name, err)
				continue
			}
			c, err := on.Run(cmds...)
			switch no := slices.Contains(refused[kind], a.name); {
			case err != nil && !no:
				t.Errorf("%s, %s: %v", kind, a.name, err)
			case err == nil && no:
				t.Errorf("%s, %s is not refused any more", kind, a.name)
			case err == nil && c.Changed() == slices.Contains(changesNothing, a.name):
				t.Errorf("%s, %s: changed is %v", kind, a.name, c.Changed())
			}
		}
	}
}

// Every command of the program is among the acts, or edits nothing.
func TestActsAreAll(t *testing.T) {
	done := map[string]bool{}
	for _, a := range acts {
		for _, kind := range []string{"plain", "rich"} {
			cmds, err := a.commands(kind, 200)
			if err != nil {
				t.Fatal(a.name, err)
			}
			for _, c := range cmds {
				done[c.Words[0]] = true
				done[strings.Join(c.Words[:min(2, len(c.Words))], " ")] = true
			}
		}
	}
	for _, c := range cli.Commands() {
		if done[c.Name] == slices.Contains(notActs, c.Name) {
			t.Errorf("%s: an act in actlist.go, or one of notActs; not both", c.Name)
		}
	}
}

// An act that takes its process with it, or too long, is told as that, and the acts
// after it are run in another.
func TestActStopped(t *testing.T) {
	program := filepath.Join(t.TempDir(), "holds")
	script := `#!/bin/sh
while read -r act || [ -n "$act" ]; do
	echo '{"Doing": "running"}'
	case $act in
	crash) echo 'panic: a fault' >&2; exit 2 ;;
	slow) exec sleep 60 ;;
	no) echo '{"Failed": "refused: no"}' ;;
	*) echo '{"Sample": {"Run": {"Clock": 5}}}' ;;
	esac
done
`
	if err := os.WriteFile(program, []byte(script), 0o700); err != nil {
		t.Fatal(err)
	}
	var got []string
	some := []act{{name: "a"}, {name: "crash"}, {name: "b"}, {name: "slow"}, {name: "no"}, {name: "c"}, {name: "crash"}}
	err := actBook{holds: program}.held(context.Background(), some, 1, 2*time.Second, func(o outcome) error {
		got = append(got, fmt.Sprintf("%s %d %s", o.Act, o.Times, o.Failed))
		return nil
	})
	want := []string{"a 1 ", "crash 0 crashed while running: panic: a fault", "b 1 ", "slow 0 over 2s while running", "no 0 refused: no", "c 1 ", "crash 0 crashed while running: panic: a fault"}
	if err != nil || !slices.Equal(got, want) {
		t.Errorf("%v\n%q\n%q", err, got, want)
	}
}

func TestMiddle(t *testing.T) {
	m := middle([]sample{{Run: spent{3, 30}}, {Run: spent{1, 50}}, {Run: spent{2, 40}, Bytes: spent{Clock: 9}}})
	if m.Run != (spent{2, 40}) || m.Bytes.Clock != 0 {
		t.Error(m)
	}
}

func TestFillIn(t *testing.T) {
	if s := fillIn("{list} {all} {mid} {mid+3} {end+1}", "rich", 100); s != "Goods Products!A1:L101 50 53 102" {
		t.Error(s)
	}
}
