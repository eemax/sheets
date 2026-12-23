package main

import (
	"errors"
	"fmt"
	"path/filepath"
	"slices"
	"strings"
	"sync"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// checkCases finds the case formulas Excel cannot load: one is enough for it
// to call the whole workbook damaged. It halves each family's list until it
// has them, so it costs little when there are none.
// With names of families, only those.
func checkCases(families []string) error {
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return err
	}
	cases, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
	}
	if len(families) > 0 {
		cases = slices.DeleteFunc(cases, func(c excel.Case) bool { return !slices.Contains(families, c.Family) })
	}
	g, err := newGraph()
	if err != nil {
		return err
	}
	var mu sync.Mutex
	var bad []excel.Case
	var fail error
	var wg sync.WaitGroup
	slots := make(chan bool, 4)
	var look func(part []excel.Case)
	look = func(part []excel.Case) {
		defer wg.Done()
		book, err := excel.CaseBook(data, part)
		if err == nil {
			slots <- true
			var s *excel.Session
			if s, err = g.Open(uploadName(part[0].Family), book); err == nil {
				err = s.Close()
			}
			<-slots
		}
		if err == nil {
			return
		}
		if _, ok := excel.WillNotOpen(err); !ok || len(part) == 1 {
			mu.Lock()
			if ok {
				bad = append(bad, part[0])
			} else {
				fail = err
			}
			mu.Unlock()
			return
		}
		wg.Add(2)
		go look(part[:len(part)/2])
		go look(part[len(part)/2:])
	}
	for i := 0; i < len(cases); {
		j := i
		for j < len(cases) && cases[j].Family == cases[i].Family {
			j++
		}
		wg.Add(1)
		go look(cases[i:j])
		i = j
	}
	wg.Wait()
	for _, c := range bad {
		fmt.Printf("%s\t%s\n", c.Family, c.Text())
	}
	fmt.Printf("%d of %d formulas are ones Excel will not load; %d calls\n", len(bad), len(cases), g.Calls.Load())
	return fail
}

// refusals asks both Excels about every line of excel.Refusals, and fails
// when one no longer says what is written there.
// With words, only the lines that hold one of them.
func refusals(words []string) error {
	list := slices.DeleteFunc(slices.Clone(excel.Refusals), func(r excel.Refusal) bool {
		return len(words) > 0 && !slices.ContainsFunc(words, func(w string) bool { return strings.Contains(r.String(), w) })
	})
	g, err := newGraph()
	if err != nil {
		return err
	}
	web := make([]string, len(list))
	var wg sync.WaitGroup
	slots := make(chan bool, 4)
	for i, r := range list {
		wg.Add(1)
		go func() {
			defer wg.Done()
			slots <- true
			defer func() { <-slots }()
			s, err := g.Open(uploadName(fmt.Sprint("refusal", i)), r.Book())
			if err == nil {
				err = s.Close()
			}
			web[i] = "opens"
			if _, no := excel.WillNotOpen(err); no {
				web[i] = "refused"
			} else if err != nil {
				web[i] = err.Error()
			}
		}()
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	wrong := 0
	for i, r := range list {
		_, _, err := d.Edit(fmt.Sprintf("refusal%d.xlsx", i), r.Book(), "", "")
		desk := openedAs("", err).Outcome
		if errors.Is(err, excel.ErrBlocked) || errors.Is(err, excel.ErrBusy) {
			wg.Wait()
			return err
		}
		if i == 0 {
			wg.Wait()
		}
		want, note := "opened opens", ""
		if r.Refused {
			want = "refused refused"
		}
		if desk+" "+web[i] != want {
			note = "  NOT WHAT refusals.go SAYS"
			wrong++
		}
		fmt.Printf("%-32.60s desktop %-8s web %s%s\n", r, desk, web[i], note)
	}
	fmt.Printf("asked %s, and Excel for the web; %d calls\n", d.Source, g.Calls.Load())
	if wrong > 0 {
		return fmt.Errorf("%d answers are not what scripts/oracle/excel/refusals.go says", wrong)
	}
	return nil
}
