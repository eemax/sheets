package cli

import (
	"bytes"
	"crypto/sha256"
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// XlsxWriter embed_image: different 8x8 PNGs with descriptions Red
// and Blue. The sheet XML itself calls both of them #VALUE!.
const pictureBook = "testdata/cell-pictures.xlsx"

func TestCellPictures(t *testing.T) {
	original, _ := partsOf(t, mustRead(t, pictureBook))
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "book.xlsx")
			rewriteParts(t, pictureBook, file, func(name string, b []byte) []byte { return b })
			run := func(args ...string) string {
				t.Helper()
				out, code := runCLI("", args...)
				if code != 0 {
					t.Fatalf("%v: %s", args, out)
				}
				return out
			}
			picture := func(row, col, n int, desc string) {
				t.Helper()
				wb, err := xlsx.Read(file)
				if err != nil {
					t.Fatal(err)
				}
				c := wb.Sheets[0].Get(row, col)
				id, alt := c.PictureInfo()
				media := original[fmt.Sprintf("xl/media/image%d.png", n)]
				if c.Kind != grid.Picture || alt != desc || id != fmt.Sprintf("%x", sha256.Sum256([]byte(media))) || media == "" {
					t.Fatalf("%s: %+v", grid.CellName(row, col), c)
				}
			}
			picture(2, 1, 1, "Red")
			picture(3, 1, 2, "Blue")
			for _, out := range []string{run("read", file), run("read", file, "--json")} {
				if strings.Contains(out, "#VALUE!") || !strings.Contains(out, "picture") || !strings.Contains(out, "Red") || !strings.Contains(out, "Blue") {
					t.Fatal(out)
				}
			}
			run("check", file)
			run("script", file, "-e", `workbook.getActiveWorksheet().getUsedRange().removeDuplicates([0],true)`)
			picture(3, 1, 2, "Blue")
			run("sort", file, "D", "Item")
			picture(2, 1, 2, "Blue")
			picture(3, 1, 1, "Red")
			run("copy", file, "D!A2", "D!C2")
			run("move", file, "D!C2", "D!D3")
			run("clear", file, "D!A2:A3")
			picture(3, 4, 2, "Blue")
			ps, _ := partsOf(t, mustRead(t, file))
			if ps["xl/media/image1.png"] != "" || strings.Contains(ps["xl/richData/rdrichvalue.xml"], "Red") || ps["xl/media/image2.png"] != original["xl/media/image2.png"] {
				t.Fatal("wrong media left after clearing")
			}
			run("check", file)
			run("clear", file, "D!D3")
			ps, _ = partsOf(t, mustRead(t, file))
			for name, b := range ps {
				if strings.HasPrefix(name, "xl/media/") || strings.Contains(strings.ToLower(name), "richdata") || name == "xl/metadata.xml" || strings.Contains(strings.ToLower(b), "richdata/") || strings.Contains(b, " vm=") {
					t.Errorf("left over in %s", name)
				}
			}
			run("check", file)
			if out := run("diff", pictureBook, file); strings.Contains(out, "#VALUE!") || !strings.Contains(out, "picture") {
				t.Fatal(out)
			}
		})
	}
}

func TestPictureIdentity(t *testing.T) {
	file := filepath.Join(t.TempDir(), "same-label.xlsx")
	rewriteParts(t, pictureBook, file, func(name string, b []byte) []byte {
		if name == "xl/richData/rdrichvalue.xml" {
			return bytes.ReplaceAll(b, []byte("Blue"), []byte("Red"))
		}
		return b
	})
	if out, code := runCLI("", "script", file, "-e", `workbook.getActiveWorksheet().getUsedRange().removeDuplicates([0],true)`); code != 0 {
		t.Fatal(out)
	}
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Fatal(err)
	}
	c := wb.Sheets[0].Get(3, 1)
	if c.Kind != grid.Picture || !strings.Contains(c.Text, "Red") {
		t.Fatalf("lost the second picture: %+v", c)
	}
}

func TestPictureBytesAndMissingLinks(t *testing.T) {
	dir := t.TempDir()
	changed := filepath.Join(dir, "changed.xlsx")
	original, _ := partsOf(t, mustRead(t, pictureBook))
	rewriteParts(t, pictureBook, changed, func(name string, b []byte) []byte {
		if name == "xl/media/image1.png" {
			return []byte(original["xl/media/image2.png"])
		}
		return b
	})
	if out, code := runCLI("", "diff", pictureBook, changed); code != 0 || strings.Count(out, "[picture ") < 2 {
		t.Fatal(out)
	}
	file := filepath.Join(dir, "unresolved.xlsx")
	rewriteParts(t, pictureBook, file, func(name string, b []byte) []byte {
		if name == "xl/richData/rdrichvalue.xml" {
			return bytes.ReplaceAll(b, []byte("<v>1</v>"), []byte("<v>9</v>"))
		}
		return b
	})
	before := mustRead(t, file)
	for _, args := range [][]string{{"script", file, "-e", `workbook.getActiveWorksheet().getUsedRange().removeDuplicates([0],true)`}, {"clear", file, "D!A2:A3"}, {"sort", file, "D", "Art"}, {"convert", file, filepath.Join(dir, "out.csv")}} {
		if out, code := runCLI("", args...); code == 0 || !strings.Contains(out, "picture") || !bytes.Equal(before, mustRead(t, file)) {
			t.Errorf("%v: %s", args, out)
		}
	}
}

func TestPictureCopies(t *testing.T) {
	file := filepath.Join(t.TempDir(), "pics.xlsx")
	rewriteParts(t, pictureBook, file, func(name string, b []byte) []byte { return b })
	for _, args := range [][]string{{"sheet", "copy", file, "D", "Other"}, {"rows", "delete", file, "D!2:3"}, {"copy", file, "Other!A2", "Other!A4", "--values"}, {"script", file, "-e", `workbook.getWorksheet("Other").getUsedRange().removeDuplicates([0],true)`}, {"set", file, "Other!A2", "new"}} {
		if out, code := runCLI("", args...); code != 0 {
			t.Fatalf("%v: %s", args, out)
		}
	}
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Fatal(err)
	}
	s := wb.Sheet("Other")
	c := s.Get(3, 1)
	if c.Kind != grid.Picture || !strings.Contains(c.Text, "Blue") || s.Get(4, 1).Kind != grid.Empty {
		t.Fatalf("wrong rows: %+v %+v", c, s.Get(4, 1))
	}
	ps, _ := partsOf(t, mustRead(t, file))
	if ps["xl/media/image1.png"] != "" || ps["xl/media/image2.png"] == "" {
		t.Fatal("wrong media left")
	}
}
