package sheets

import (
	"os"
	"strings"
	"testing"
)

func TestHeldCellPicture(t *testing.T) {
	data, err := os.ReadFile("internal/cli/testdata/cell-pictures.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open("pics.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	original := w.Cell(Place{"D", 3, 1})
	if original.Kind != Picture || original.Text != "Blue" || original.PictureID == "" || !strings.Contains(original.String(), "picture") {
		t.Fatalf("%+v", original)
	}
	for _, step := range [][]string{{"rows", "insert", "D!2"}, {"cols", "insert", "D!A"}, {"clear", "D!B3"}, {"style", "D!B4", "bold"}, {"copy", "D!B4", "D!D4", "--values"}, {"move", "D!D4", "D!F4"}, {"cols", "delete", "D!B"}} {
		w = run(t, w, step...).After
	}
	before := w.state.Written()
	info, err := w.Run(Cmd("info"))
	if err != nil || !strings.Contains(info.Said[0].Text, "pictures in cells") || w.state.Written() != before {
		t.Fatalf("info lost the picture or wrote the file: %v, %v", info, err)
	}
	if got := w.Cell(Place{"D", 4, 5}); got != original {
		t.Errorf("held version: %+v", got)
	}
	out, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	reopened, err := Open("pics.xlsx", out)
	if err != nil {
		t.Fatal(err)
	}
	if got := reopened.Cell(Place{"D", 4, 5}); got != original {
		t.Errorf("reopened: %+v", got)
	}
}
