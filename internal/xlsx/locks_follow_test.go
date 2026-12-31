package xlsx

import (
	"reflect"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestProtectionAfterDeletionRuns(t *testing.T) {
	runs := []grid.Run{{From: 8, To: 9}, {From: 5, To: 5}, {From: 1, To: 2}}
	var oneAtATime LockEdit
	for _, r := range runs {
		w := &Went{LineOp: LineOp{Sheet: "Data", At: r.From, N: r.From - r.To - 1}}
		oneAtATime.Steps = append(oneAtATime.Steps, LockStep{Went: w})
	}
	bulk := LockEdit{Steps: []LockStep{{Went: oneAtATime.Steps[0].Went, Deleted: grid.Deleted(runs)}}}
	sheet := &readSheet{SheetSight: SheetSight{
		Rows:         []RowSize{{From: 1, To: 2, Hidden: true}, {From: 3, To: 4, Height: 20}, {From: 5, To: 8, Hidden: true}, {From: 9, To: 10, Height: 20}},
		Outline:      grid.Outline{Rows: []grid.Level{{From: 2, To: 5, Level: 1}, {From: 6, To: 9, Level: 2}}},
		Notes:        []grid.Note{{Row: 5, Col: 1}, {Row: 7, Col: 3}},
		Conditionals: []Conditional{{Ranges: sqrefRanges("C3:C10"), Rule: "=$A3>0"}},
	}}
	type result struct {
		sizes   lockSizes
		outline grid.Outline
		carried *readSheet
	}
	run := func(edit LockEdit) result {
		z, o := sizesOf(sheet), sheet.Outline
		for _, step := range edit.Steps {
			step.move(&z, &o)
		}
		return result{z, o, edit.carried(sheet)}
	}
	if got, want := run(bulk), run(oneAtATime); !reflect.DeepEqual(got, want) {
		t.Fatalf("deletion runs: %+v, one at a time: %+v", got, want)
	}
}
