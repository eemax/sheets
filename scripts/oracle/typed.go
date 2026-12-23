package main

import (
	"errors"
	"flag"
	"fmt"
	"os"
	"slices"
	"strings"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// typedBatch is how many formulas are typed into one workbook: each batch is
// one call, which other sessions wait for.
const typedBatch = excel.OwnBatch

// recordTyped has desktop Excel take each formula of the case lists as if a
// person typed it, and writes how it stored each (plain, or as a dynamic
// array) and what it showed: what sheets set is held to.
func recordTyped(args []string) error {
	fs := flag.NewFlagSet("record-typed", flag.ExitOnError)
	limit := fs.Int("limit", 0, "type only so many, and print them")
	fresh := fs.Bool("new", false, "type only the formulas not recorded yet, and keep the other answers; refused where Excel is another than theirs")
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
	kept := map[string]excel.Typed{}
	source := ""
	if *fresh {
		b, err := os.ReadFile(excel.TypedFile)
		if err != nil {
			return err
		}
		had, err := excel.ParseTyped(b)
		if err != nil {
			return err
		}
		source = had.Source
		for _, t := range had.Typed {
			kept[t.Formula] = t
		}
	}
	all := forms
	forms = slices.DeleteFunc(slices.Clone(forms), func(f string) bool { _, ok := kept[f]; return ok })
	if *limit > 0 {
		forms = forms[:min(*limit, len(forms))]
	}
	out := &excel.TypedAnswers{}
	// save writes what is recorded so far with --new, for the next one to go on
	// from where Excel stopped answering.
	save := func() error {
		// The day is part of a source: what must be the same is Excel.
		a, _, _ := strings.Cut(source, "; 20")
		if b, _, _ := strings.Cut(out.Source, "; 20"); out.Source != "" && a != b {
			return fmt.Errorf("the answers kept are from %s, and this is %s: record them all", source, out.Source)
		}
		now := &excel.TypedAnswers{Source: out.Source}
		if now.Source == "" {
			now.Source = source
		}
		for _, t := range out.Typed {
			kept[t.Formula] = t
		}
		for _, f := range all {
			if t, ok := kept[f]; ok {
				now.Typed = append(now.Typed, t)
			}
		}
		return os.WriteFile(excel.TypedFile, now.Bytes(), 0o644)
	}
	for len(forms) > 0 {
		batch := forms[:min(typedBatch, len(forms))]
		forms = forms[len(batch):]
		start := time.Now()
		got, from, err := typeBatch(data, batch)
		out.Source = from
		if err != nil {
			return errors.Join(fmt.Errorf("after %d formulas", len(out.Typed)), err)
		}
		out.Typed = append(out.Typed, got...)
		if *fresh && *limit == 0 {
			if err := save(); err != nil {
				return err
			}
		}
		fmt.Printf("%d typed, the last %d in %s\n", len(out.Typed), len(batch), time.Since(start).Round(time.Second))
	}
	if *fresh && *limit == 0 {
		return save()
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
	free, err := lockDesktop("oracle record-typed")
	if err != nil {
		return nil, "", err
	}
	defer free()
	d, err := excel.NewDesktop()
	if err != nil {
		return nil, "", err
	}
	defer d.Close()
	d.Timeout = 5 * time.Minute
	got, err := d.Type(data, batch)
	return got, d.Source.String(), err
}
