package main

import (
	"errors"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const editsDir = "internal/cli/testdata/excel-edits"

// recordEdits has desktop Excel make each edit of the scenarios, and
// writes what it did as the fixtures the tests hold sheets to.
func recordEdits(args []string) error {
	fs := flag.NewFlagSet("record-edits", flag.ExitOnError)
	raw := fs.String("raw", filepath.Join(rawDir(), "edits"), "folder for the workbooks before and as Excel saved them")
	only := parse(fs, args)
	edits, err := excel.ReadEdits(filepath.Join(editsDir, "cases"), ".")
	if err != nil {
		return err
	}
	if err := os.MkdirAll(*raw, 0o755); err != nil {
		return err
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	d.Timeout = 5 * time.Minute // Excel now and then answers nothing for a while, and then goes on
	n := 0
	for _, e := range edits {
		if !asked(only, e.Name) {
			continue
		}
		a, saved, err := d.Do(e)
		if err != nil {
			return fmt.Errorf("%s: %w", e.Name, err)
		}
		err = errors.Join(
			os.WriteFile(filepath.Join(*raw, e.Name+".before.xlsx"), e.Before, 0o644),
			os.WriteFile(filepath.Join(*raw, e.Name+".excel.xlsx"), saved, 0o644),
			os.WriteFile(filepath.Join(editsDir, e.Name+".txt"), a.Bytes(), 0o644))
		if err != nil {
			return err
		}
		n++
		fmt.Printf("%s: %d lines refused\n", e.Name, len(a.Refused))
	}
	fmt.Printf("%d edits recorded, asked %s\n", n, d.Source)
	return nil
}

// asked tells whether an edit is among those named, by name or by a pattern
// (table-*); all are, when none is.
func asked(only []string, name string) bool {
	for _, p := range only {
		if ok, _ := filepath.Match(p, name); ok {
			return true
		}
	}
	return len(only) == 0
}
