package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestRefreshNamedOutputs(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	file, old := filepath.Join(dir, "now.xlsx"), filepath.Join(dir, "old.xlsx")
	draw, report := filepath.Join(dir, "look.png"), filepath.Join(dir, "report.md")
	run := func(ok bool, args ...string) string {
		t.Helper()
		out, code := runCLI("", args...)
		if (code == 0) != ok {
			t.Fatalf("%v: %d %s", args, code, out)
		}
		return out
	}
	run(true, "set", old, "Data!A1", "Item", "Data!A2", "Plum")
	run(true, "set", file, "Data!A1", "Item", "Data!A2", "Pear")
	run(true, "render", old, "-o", draw)
	first := mustRead(t, draw)
	run(false, "render", file, "--replace")
	run(false, "render", file, "-o", draw)
	run(true, "render", file, "-o", draw, "--replace", "--dry-run")
	if !bytes.Equal(first, mustRead(t, draw)) {
		t.Fatal("changed an occupied name")
	}
	run(true, "render", file, "-o", draw, "--replace")
	if bytes.Equal(first, mustRead(t, draw)) {
		t.Fatal("drawing did not change")
	}
	link := filepath.Join(dir, "linked.png")
	if err := os.Symlink(file, link); err == nil {
		was := mustRead(t, file)
		run(false, "render", file, "-o", link, "--replace")
		if !bytes.Equal(was, mustRead(t, file)) {
			t.Fatal("followed a link")
		}
	}
	check := []string{"check", file, "--against", old, "--receipt", report}
	run(true, check...)
	run(false, check...)
	pic := filepath.Join(dir, "report-1-after.png")
	if err := os.WriteFile(pic, []byte("someone else's picture"), 0644); err != nil {
		t.Fatal(err)
	}
	run(true, append(check, "--replace")...)
	if string(mustRead(t, pic)) != "someone else's picture" || !strings.Contains(string(mustRead(t, report)), "report-v2-1-after.png") {
		t.Fatal("receipt did not choose a fresh name")
	}
	mustRead(t, filepath.Join(dir, "report-v2-1-after.png"))
}
