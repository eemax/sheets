// Command sheets reads, writes and formats spreadsheets for AI agents.
package main

import (
	"os"
	"runtime/debug"
	"slices"

	"github.com/eemax/sheets/internal/cli"
)

func main() {
	// A large workbook is read in pieces, side by side, which leaves more
	// behind at once: it is collected sooner then, so that this takes no more
	// memory than one piece after the other. A small one is not worth it.
	if os.Getenv("GOGC") == "" && slices.ContainsFunc(os.Args[1:], large) {
		debug.SetGCPercent(40)
	}
	cli.EndOnSignal(os.Stderr)
	os.Exit(cli.Main(os.Args[1:], os.Stdin, os.Stdout, os.Stderr))
}

// large tells whether an argument is a file of a quarter of a megabyte or more.
func large(arg string) bool {
	fi, err := os.Stat(arg)
	return err == nil && fi.Mode().IsRegular() && fi.Size() >= 1<<18
}
