package main

import (
	"fmt"
	"path/filepath"
	"sync"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// checkCases finds the case formulas Excel cannot load: one is enough for it
// to call the whole workbook damaged. It halves each family's list until it
// has them, so it costs little when there are none.
func checkCases([]string) error {
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return err
	}
	cases, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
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
