package cli

import (
	"bytes"
	"encoding/json"
	"strings"
	"testing"
)

func TestUnknownCommands(t *testing.T) {
	wantError := func(args []string, words ...string) {
		t.Helper()
		var out, bad bytes.Buffer
		code := Main(args, strings.NewReader(""), &out, &bad)
		var msg struct{ Error string }
		if code != 1 || out.Len() != 0 || json.Unmarshal(bad.Bytes(), &msg) != nil || msg.Error == "" {
			t.Fatalf("%q: exit %d, out %s, err %s", args, code, out.String(), bad.String())
		}
		for _, word := range words {
			if !strings.Contains(msg.Error, word) {
				t.Errorf("%q: missing %q in %s", args, word, msg.Error)
			}
		}
	}
	for _, group := range (&app{}).root().Commands() {
		if !group.HasSubCommands() {
			continue
		}
		var names []string
		for _, c := range group.Commands() {
			names = append(names, c.Name())
		}
		wantError([]string{group.Name(), "typo", "b.xlsx", "--json"}, names...)
		wantError([]string{"--json", group.Name(), "typo", "b.xlsx"}, names...)
	}
	wantError([]string{"help", "typo", "--json"}, "read", "sheet")
	wantError([]string{"--json", "help", "sheet", "typo"}, "rename", "move")
	wantError([]string{"completion", "typo", "--json"}, "bash", "zsh")
	wantError([]string{"typo", "--json"}, "read", "sheet")
	wantError([]string{"--json", "typo"}, "read", "sheet")
	wantError([]string{"read", "--badflag", "--json"}, "badflag")
	wantError([]string{"--json", "read", "--badflag"}, "badflag")
	wantError([]string{"sheet", "rename", "a.xlsx", "Next", "--json"}, "sheet rename <file> <sheet> <new-name>")
	wantError([]string{"fmt", "a.xlsx", "Next", "--json"}, "fmt a.xlsx --sheet Next")
	wantError([]string{"do", "b.xlsx", "typo", "--json"}, "read", "sheet")
	wantError([]string{"--json", "do", "b.xlsx", "sheet typo"}, "rename", "add")
	if _, err := RunHeld("b.xlsx", nil, []HeldStep{{Args: []string{"typo"}}}); err == nil || !strings.Contains(err.Error(), "sheet") {
		t.Fatalf("held command choices: %v", err)
	}
	if requestedJSON([]string{"set", "a.xlsx", "A1", "--", "--json"}) {
		t.Error("a value after -- is no flag")
	}
}
