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

// typedBatch is how many formulas are typed into one workbook: each batch is
// one call, which other sessions wait for.
const typedBatch = 250

// recordTyped has desktop Excel take each formula of the case lists as if a
// person typed it, and writes how it stored each (plain, or as a dynamic
// array) and what it showed: what sheets set is held to.
func recordTyped(args []string) error {
	fs := flag.NewFlagSet("record-typed", flag.ExitOnError)
	limit := fs.Int("limit", 0, "type only so many, and print them")
	parse(fs, args)
	data, err := excel.ReadData(casesDir + "/data.txt")
	if err != nil {
		return err
	}
	cases, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
	}
	forms := excel.TypedFormulas(cases)
	if *limit > 0 {
		forms = forms[:min(*limit, len(forms))]
	}
	out := &excel.TypedAnswers{}
	for len(forms) > 0 {
		batch := forms[:min(typedBatch, len(forms))]
		forms = forms[len(batch):]
		start := time.Now()
		got, source, err := typeBatch(data, batch)
		out.Source = source
		if err != nil {
			return errors.Join(fmt.Errorf("after %d formulas", len(out.Typed)), err)
		}
		out.Typed = append(out.Typed, got...)
		fmt.Printf("%d typed, the last %d in %s\n", len(out.Typed), len(batch), time.Since(start).Round(time.Second))
	}
	if *limit > 0 {
		fmt.Print(string(out.Bytes()))
		return nil
	}
	return os.WriteFile(excel.TypedFile, out.Bytes(), 0o644)
}

// typeBatch types one batch while it holds the lock of desktop Excel, which
// every session on this Mac shares (docs/excel-oracle.md).
func typeBatch(data *excel.Data, batch []string) ([]excel.Typed, string, error) {
	lock := filepath.Join(rawDir(), "desktop.lock")
	for i := 0; os.Mkdir(lock, 0o755) != nil; i++ {
		if i == 600 {
			return nil, "", fmt.Errorf("%s has been taken for 20 minutes", lock)
		}
		time.Sleep(2 * time.Second)
	}
	defer os.RemoveAll(lock)
	if err := os.WriteFile(filepath.Join(lock, "owner"), []byte("oracle record-typed\n"), 0o644); err != nil {
		return nil, "", err
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return nil, "", err
	}
	defer d.Close()
	d.Timeout = 5 * time.Minute
	got, err := d.Type(data, batch)
	return got, d.Source.String(), err
}
