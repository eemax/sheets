package sheets_test

import (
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
