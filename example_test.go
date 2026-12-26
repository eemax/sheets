package sheets_test

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"strings"
	"time"

	"github.com/eemax/sheets"
	"github.com/xuri/excelize/v2"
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

// What a filter would show, what its button offers and the order of a sort, of a
// workbook that stays as it is; and then the same filter in the file, for all to see.
func ExampleWorkbook_Filter() {
	book := costs()
	cheap := sheets.Condition{Words: "Price < 9"}
	shown, err := book.Filter("Costs", cheap)
	if err != nil {
		fmt.Println(err) // as the filter command says it
		return
	}
	fmt.Println(shown.Area, shown.Rows)
	items, err := book.Choices("Costs", "Item", cheap)
	if err != nil {
		panic(err)
	}
	for _, c := range items {
		fmt.Println(c.Shown, c.Rows, "Item in "+c.Word)
	}
	rows, err := shown.Order("Pieces:desc")
	if err != nil {
		panic(err)
	}
	fmt.Println(rows)

	change, err := book.Run(sheets.Cmd("filter", "Costs", cheap.Words))
	if err != nil {
		panic(err)
	}
	filters, err := change.After.Filters("Costs")
	if err != nil {
		panic(err)
	}
	fmt.Println(filters[0].Conditions[0].Words, filters[0].Rows)
	// Output:
	// Costs!A1:D4 [2 4]
	// Cap 1 Item in Cap
	// Mug 1 Item in Mug
	// [4 2]
	// Price < 9 [2 4]
}

// A workbook drawn before it is read.
func ExampleBegin() {
	data, err := costs().Bytes()
	if err != nil {
		panic(err)
	}
	book, err := sheets.Begin("Costs.xlsx", data)
	if err != nil {
		fmt.Println(err) // no workbook at all
		return
	}
	sheet := book.Sheets()[0]
	view, err := book.First(sheet)
	if err != nil {
		panic(err)
	}
	for p, c := range book.Cells(sheets.Area{Sheet: view.Sheet, Row1: 1, Col1: 1, Row2: 2, Col2: 2}) {
		fmt.Println(p, c)
	}
	if err := book.Wait(); err != nil { // a fault further on in the file
		fmt.Println(err)
		return
	}
	fmt.Println(book.Has(book.Used(sheet)), book.Used(sheet))
	// Output:
	// Costs!A1 Item
	// Costs!B1 Price
	// Costs!A2 Cap
	// Costs!B2 4
	// true Costs!A1:D4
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

// What a program offers while a formula is typed.
func ExampleFunctions() {
	for _, f := range sheets.Functions() {
		if strings.HasPrefix(f.Name, "SUMI") {
			fmt.Println(f)
		}
	}
	// Output:
	// SUMIF(range, criteria, [sum_range])
	// SUMIFS(sum_range, criteria_range1, criteria1, ...)
}

// Why a result is not known, asked of a cell that only reads the one it comes from.
func ExampleWorkbook_Why() {
	change, err := costs().Run(
		sheets.Cmd("set", "Costs!E2", `=CUBEVALUE("Sales",A2)`),
		sheets.Cmd("set", "Costs!F2", "=E2*2"))
	if err != nil {
		panic(err)
	}
	book := change.After
	cell := sheets.Place{Sheet: "Costs", Row: 2, Col: 6}
	if book.Cell(cell).Unknown {
		why, from := book.Why(cell)
		fmt.Printf("%s: %s\n", from, why)
	}
	// Output:
	// Costs!E2: CUBEVALUE is not supported by the sheets calculator
}

// A CSV file with one cell changed: all else is as it was, to the byte.
func ExampleWorkbook_Bytes_csv() {
	book, err := sheets.Open("prices.csv", []byte("Item;Price;Note\r\n\"Cap\";1,50;\"a; b\"\r\nBag;12,00;\r\n"))
	if err != nil {
		panic(err)
	}
	change, err := book.Run(sheets.Cmd("set", "B3", "13.25"))
	if err != nil {
		panic(err)
	}
	data, err := change.After.Bytes()
	if err != nil {
		panic(err)
	}
	fmt.Print(strings.ReplaceAll(string(data), "\r\n", "\n"))
	// Output:
	// Item;Price;Note
	// "Cap";1,50;"a; b"
	// Bag;13,25;
}

// Two workbooks a program holds, asked together; the price was typed just now.
func ExampleQuery() {
	prices, err := sheets.Open("prices.csv", []byte("Item,Price\nCap,20\nBag,35\n"))
	if err != nil {
		panic(err)
	}
	change, err := prices.Run(sheets.Cmd("set", "B2", "25"))
	if err != nil {
		panic(err)
	}
	answer, err := sheets.Query(
		"SELECT c.Item, p.Price - c.Price AS Margin FROM costs.Costs c JOIN list.prices p USING (Item) ORDER BY Margin",
		map[string]*sheets.Workbook{"costs": costs(), "list": change.After})
	if err != nil {
		fmt.Println(err)
		return
	}
	fmt.Println(answer.Columns)
	for _, row := range answer.Rows {
		fmt.Println(row...)
	}
	// Output:
	// [Item Margin]
	// Cap 21
	// Bag 26
}

// A column that would take minutes: a program ends it, or lets it have so much time and
// no more, and hears how far it is.
func ExampleWithin() {
	var in strings.Builder
	in.WriteString("Units\n")
	for i := range 5000 {
		fmt.Fprintln(&in, i%97)
	}
	book, _ := sheets.New("Units.xlsx")
	change, err := book.Run(sheets.Command{Words: []string{"write", "Units!A1"}, Input: in.String()})
	if err != nil {
		panic(err)
	}
	book = change.After
	slow := sheets.Cmd("set", "Units!B2:B5001", "=SUM(MAP($A$2:$A$5001,LAMBDA(x,ABS(x-A2))))")

	// Ended: the workbook is as it was.
	ctx, cancel := context.WithTimeout(context.Background(), 200*time.Millisecond)
	defer cancel()
	_, err = sheets.Within(ctx, func() (*sheets.Change, error) { return book.Run(slow) })
	fmt.Println(errors.Is(err, sheets.ErrEnded), book.Used("Units"))

	// Half a second for the formulas: what there was no time for is unknown, and says so.
	heard := false
	ctx = sheets.WithTime(context.Background(), 500*time.Millisecond)
	ctx = sheets.WithProgress(ctx, func(done, of int) { heard = heard || of > 0 && done <= of })
	change, err = sheets.Within(ctx, func() (*sheets.Change, error) { return book.Run(slow) })
	if err != nil {
		panic(err)
	}
	last := sheets.Place{Sheet: "Units", Row: 5001, Col: 2}
	why, _ := change.After.Why(last)
	fmt.Println(change.After.Cell(last).Unknown, why, heard)

	// Output:
	// true Units!A1:A5001
	// true not computed in the time allowed true
}

// A file another program wrote may hold formulas without results. Settled once, in the time
// there is, nobody who looks after that waits for them.
func ExampleWorkbook_Settle() {
	f := excelize.NewFile()
	f.SetCellValue("Sheet1", "A1", 40)
	f.SetCellFormula("Sheet1", "B1", "A1*2")
	data, err := f.WriteToBuffer()
	if err != nil {
		panic(err)
	}
	book, err := sheets.Open("Costs.xlsx", data.Bytes())
	if err != nil {
		panic(err)
	}
	second := sheets.WithTime(context.Background(), time.Second)
	book, err = sheets.Within(second, book.Settle)
	if err != nil {
		panic(err)
	}
	fmt.Println(book.Cell(sheets.Place{Sheet: "Sheet1", Row: 1, Col: 2}))
	// Output: 80
}
