package sheets_test

import (
	"bytes"
	"testing"

	"github.com/eemax/sheets"
)

// A filter leaves a workbook in memory that is the one its file reads as: its
// cells, its looks, and what the edits after it come to.
func TestFilterHeld(t *testing.T) {
	w := ledHistory(t, `sheet add S
set S!A1 name S!B1 price S!C1 qty S!A2 ash S!B2 5 S!C2 1 S!A3 bay S!B3 9 S!C3 2 S!A4 cob S!B4 7 S!C4 3 S!A5 dun S!B5 3 S!C5 4 S!E1 =SUBTOTAL(109,B2:B5) S!F1 =E1*2
sheet add T
set T!A1 name T!B1 price T!A2 ash T!B2 5 T!A3 bay T!B3 9 T!A4 cob T!B4 7 T!E1 =SUBTOTAL(109,B2:B4)
table add T!A1:B4 Stock`).Now()
	for _, line := range []string{
		"filter S!A1:C5 'price > 4'", "filter S 'qty > 1'", "set S!B3 1", "filter S --reapply", "style S!B2:B4 format=0.00",
		"filter S --replace 'price top 2'", "filter S --clear", "set S!A3 elm", "filter S --off", "filter S!A1:C5 'price > 4'", "filter S --clear", "sort S!A1:C5 qty:desc",
		"filter T 'price > 6'", "set T!B2 8", "filter T --reapply", "rows insert S!3", "filter T --clear", "filter T --off",
	} {
		cs, err := sheets.Parse(line)
		if err != nil {
			t.Fatal(err)
		}
		held, err := w.Run(cs...)
		if err != nil {
			t.Fatalf("%s: %v", line, err)
		}
		data, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		again, err := sheets.Open("t.xlsx", data)
		if err != nil {
			t.Fatal(err)
		}
		fresh, err := again.Run(cs...)
		if err != nil {
			t.Fatalf("%s, reopened: %v", line, err)
		}
		if d := stateDiffers(everyState(fresh.After), everyState(held.After)); d != "" {
			t.Errorf("%s: %s", line, d)
		}
		x, err := held.After.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		y, err := fresh.After.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.Equal(x, y) {
			t.Errorf("%s: the file differs from the one made after opening it again", line)
		}
		read, err := sheets.Open("t.xlsx", x)
		if err != nil {
			t.Fatal(err)
		}
		if d := stateDiffers(everyState(read), everyState(held.After)); d != "" {
			t.Errorf("%s: read back, %s", line, d)
		}
		w = held.After
	}
}
