package sheets_test

import (
	"encoding/json"
	"fmt"

	"github.com/eemax/sheets"
)

func costs() *sheets.Workbook {
	book, err := sheets.New("Costs.xlsx")
	if err != nil {
		panic(err)
	}
	change, err := book.Run(sheets.Command{
		Words: []string{"write", "Costs!A1"},
		Input: "Item\tPrice\tPieces\tTotal\nCap\t4\t10\t=B{r}*C{r}\nBag\t9\t3\t=B{r}*C{r}\nMug\t2\t50\t=B{r}*C{r}\n",
	})
	if err != nil {
		panic(err)
	}
	return change.After
}

// A typed cell, and what moved with it.
func Example() {
	book := costs()
	change, err := book.Run(sheets.Cmd("set", "Costs!B2", "5"))
	if err != nil {
		fmt.Println(err) // it was refused, and says why
		return
	}
	for _, c := range change.Cells() {
		fmt.Println(c.Place, c.Before, "→", c.After)
	}
	// The workbook before is still there: keeping it is undo.
	total := sheets.Place{Sheet: "Costs", Row: 2, Col: 4}
	fmt.Println(book.Cell(total), change.After.Cell(total))
	// Output:
	// Costs!B2 4 → 5
	// Costs!D2 40 → 50
	// 40 50
}

// A change taken out of the middle: the sort goes, and what was typed after it
// stays with its row.
func ExampleChange_Again() {
	book := costs()
	sorted, err := book.Run(sheets.Cmd("sort", "Costs", "Price"))
	if err != nil {
		panic(err)
	}
	typed, err := sorted.After.Run(sheets.Cmd("set", "Costs!B2", "3")) // the mug's
	if err != nil {
		panic(err)
	}
	again, err := typed.Again(book, sorted.Way.Back())
	if err != nil {
		panic(err)
	}
	fmt.Println(again.Commands[0])
	for p, c := range again.After.Cells(sheets.Area{Sheet: "Costs", Row1: 2, Col1: 1, Row2: 4, Col2: 2}) {
		fmt.Println(p, c)
	}
	// Output:
	// set 'Costs!B4' 3
	// Costs!A2 Cap
	// Costs!B2 4
	// Costs!A3 Bag
	// Costs!B3 9
	// Costs!A4 Mug
	// Costs!B4 3
}

// A history, any change of which comes out and goes back in with one call, and
// which a program keeps over a restart.
func ExampleHistory() {
	h := sheets.NewHistory(costs())
	for _, words := range [][]string{
		{"sort", "Costs", "Price"},
		{"set", "Costs!E2:E4", "=B2*2"}, // filled down, as in Excel
		{"set", "Costs!B2", "3"},        // the mug's
	} {
		change, err := h.Now().Run(sheets.Cmd(words...))
		if err != nil {
			panic(err)
		}
		if h, err = h.Then(change); err != nil {
			panic(err)
		}
	}
	without, err := h.Without(0) // the sort
	if err != nil {
		fmt.Println(err) // it cannot come out, and why
		return
	}
	for row := 2; row <= 4; row++ {
		at := func(col int) sheets.Place { return sheets.Place{Sheet: "Costs", Row: row, Col: col} }
		book := without.Now()
		fmt.Println(book.Cell(at(1)), book.Cell(at(2)), book.Cell(at(5)).Formula, book.Cell(at(5)))
	}
	// What to keep: the workbook it began with, and the history as JSON.
	kept, err := json.Marshal(without)
	if err != nil {
		panic(err)
	}
	again, err := sheets.OpenHistory(costs(), kept)
	if err != nil {
		panic(err)
	}
	back, err := again.With(0)
	if err != nil {
		panic(err)
	}
	fmt.Println(back.Now().Cell(sheets.Place{Sheet: "Costs", Row: 2, Col: 1}))
	// Output:
	// Cap 4 =B2*2 8
	// Bag 9 =B3*2 18
	// Mug 3 =B4*2 6
	// Mug
}
