package cli

import (
	"bytes"
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// Several disjoint deletions, some through notes and some above them.
// The shadow on a surviving note is not recreated by the note command.
func TestNoteBoxesAfterDuplicates(t *testing.T) {
	before := followBook(t, func(f *excelize.File) error {
		for i, key := range []string{"a", "a", "b", "a", "c", "c", "d", "d", "e"} {
			if err := f.SetCellStr("Data", fmt.Sprintf("A%d", i+2), key); err != nil {
				return err
			}
			if err := f.AddComment("Data", excelize.Comment{Cell: fmt.Sprintf("B%d", i+2), Text: fmt.Sprintf("item %d", i+2), Author: "Reader"}); err != nil {
				return err
			}
		}
		return nil
	})
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "notes.xlsx")
			rewriteParts(t, before, file, func(name string, b []byte) []byte {
				if strings.HasSuffix(name, ".vml") {
					for i := 2; i <= 10; i++ {
						b = bytes.Replace(b, []byte(`color="black"`), []byte(fmt.Sprintf(`color="#CAFE%02d"`, i)), 1)
					}
				}
				return b
			})
			out, code := runCLI("", "script", file, "-e", `workbook.getWorksheet("Data").getUsedRange().removeDuplicates([0], true)`)
			if code != 0 {
				t.Fatal(out)
			}
			ps, _ := partsOf(t, mustRead(t, file))
			boxes := strings.Split(ps["xl/drawings/vmlDrawing1.vml"], "<v:shape ")[1:]
			if len(boxes) != 5 {
				t.Fatalf("got %d boxes", len(boxes))
			}
			for i, was := range []int{2, 4, 6, 8, 10} {
				if !strings.Contains(boxes[i], fmt.Sprintf(`color="#CAFE%02d"`, was)) || !strings.Contains(boxes[i], fmt.Sprintf("<x:Row>%d</x:Row>", i+1)) {
					t.Fatalf("wrong box after duplicate removal: %s", boxes[i])
				}
			}
		})
	}
}
