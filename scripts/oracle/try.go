package main

import (
	"errors"
	"flag"
	"fmt"
	"os"
	"strings"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// try types formulas, a line of a file each, into desktop Excel beside the
// cases' data, and prints how it stores each and what it shows: for learning a
// thing before a case is written for it.
func try(args []string) error {
	fs := flag.NewFlagSet("try", flag.ExitOnError)
	in := fs.String("in", "", "a file of formulas, one a line, with or without a leading = or ~=")
	parse(fs, args)
	b, err := os.ReadFile(*in)
	if err != nil {
		return err
	}
	data, err := excel.ReadData(casesDir + "/data.txt")
	if err != nil {
		return err
	}
	var forms []string
	for _, l := range strings.Split(string(b), "\n") {
		if l = strings.TrimSpace(l); l != "" && l[0] != '#' {
			forms = append(forms, strings.TrimPrefix(strings.TrimPrefix(l, "~"), "="))
		}
	}
	if len(forms) == 0 {
		return errors.New("try wants --in <a file with formulas>")
	}
	for len(forms) > 0 {
		batch := forms[:min(excel.OwnBatch, len(forms))]
		forms = forms[len(batch):]
		got, _, err := typeBatch(data, batch)
		if err != nil {
			return err
		}
		for _, t := range got {
			fmt.Printf("%s\t=%s\t%s\t%s%s\n", t.Kind, t.Formula, t.Shows, t.Stored, t.Refused)
		}
	}
	return nil
}
