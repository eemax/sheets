package main

import (
	"context"
	"os"
	"os/exec"
	"path/filepath"
	"testing"
	"time"
)

// The read flushes the edit into the batch. The regexp then stays in a
// built-in where neither JavaScript interrupts nor workbook polls reach.
// Bound the subprocess independently in case the deadline regresses.
func TestScriptDeadline(t *testing.T) {
	const script = `
		const cell = workbook.getActiveWorksheet().getRange("A1");
		cell.setValue(42);
		if (cell.getValue() !== 42) throw Error("edit failed");
		/^(a+)+\1$/.test("a".repeat(40)+"b");
	`
	const message = "script stopped: the script ran longer than 200ms (--timeout); nothing was saved"
	const before = "1,2\n"
	for _, format := range []string{"text", "json"} {
		t.Run(format, func(t *testing.T) {
			dir := t.TempDir()
			file := filepath.Join(dir, "data.csv")
			if err := os.WriteFile(file, []byte(before), 0600); err != nil {
				t.Fatal(err)
			}
			args := []string{"script", file, "--timeout", "200ms", "-e", script}
			want := "error: " + message + "\n"
			if format == "json" {
				args = append(args, "--json")
				want = "{\"error\":\"" + message + "\"}\n"
			}
			ctx, cancel := context.WithTimeout(t.Context(), 4*time.Second)
			defer cancel()
			cmd := exec.CommandContext(ctx, "sheets", args...)
			cmd.Env = append(os.Environ(), "SHEETS_HELD=", "SHEETS_UNDO=off", "GOMAXPROCS=2", "GOMEMLIMIT=96MiB")
			out, err := cmd.CombinedOutput()
			if ctx.Err() != nil || cmd.ProcessState == nil || cmd.ProcessState.ExitCode() != 1 || string(out) != want {
				t.Errorf("expected a timeout from sheets, got %v (%v): %s", err, ctx.Err(), out)
			}
			if got, err := os.ReadFile(file); err != nil || string(got) != before {
				t.Errorf("file after timeout: %q, %v", got, err)
			}
			if files, err := os.ReadDir(dir); err != nil || len(files) != 1 {
				t.Errorf("files left after timeout: %v, %v", files, err)
			}
		})
	}
}
