package delim

import (
	"bytes"
	"encoding/binary"
	"strings"
	"testing"
	"unicode/utf16"

	"github.com/eemax/sheets/internal/grid"
)

func unmarked(text string, order binary.AppendByteOrder) []byte {
	var b []byte
	for _, u := range utf16.Encode([]rune(text)) {
		b = order.AppendUint16(b, u)
	}
	return b
}

func TestEditUnmarkedUTF16(t *testing.T) {
	for enc, order := range map[string]binary.AppendByteOrder{"utf-16le": binary.LittleEndian, "utf-16be": binary.BigEndian} {
		for name, text := range map[string]string{
			"stock.csv": "Item,Qty\r\nMug,4\r\nBowl,17\r\n",
			"stock.tsv": "Item\tQty\n\"Café\n😀\"\t4\nĀbols\t17",
			"cost.csv":  "商品;価格\n一;4,5\n二;17\n",
		} {
			f, err := Parse(unmarked(text, order), name)
			if err != nil {
				t.Fatalf("%s %s: %v", enc, name, err)
			}
			if f.Dialect.Encoding != enc || f.Dialect.BOM || f.Broken || f.Len() != 3 || f.Cols() != 2 || f.Row(2)[1] != "17" {
				t.Fatalf("%s %s: read %q as %+v", enc, name, f.text, f.Dialect)
			}
			got := encodeSame(t, f, func(s *grid.Sheet) {
				s.Set(3, 2, grid.Cell{Kind: grid.Number, Num: 28})
			})
			want := strings.Replace(text, "17", "28", 1)
			if !bytes.Equal([]byte(got), unmarked(want, order)) {
				t.Fatalf("%s %s: wrote %q, want only the last amount changed", enc, name, got)
			}
			for _, known := range []*Dialect{nil, &f.Dialect} {
				back, err := ParseAs([]byte(got), name, known)
				if err != nil || back.text != want || back.Dialect != f.Dialect {
					t.Fatalf("%s %s: reopened as %+v (%v)", enc, name, back, err)
				}
			}
		}
	}
}

func TestRefuseUnclearUTF16(t *testing.T) {
	le := unmarked("Item,Qty\n", binary.LittleEndian)
	for _, data := range [][]byte{
		[]byte("a,\x00b\nc,d\n"),
		[]byte("a\x00"),
		[]byte("a\x00\x00\x00,\x00\x00\x00b\x00\x00\x00"),
		le[:len(le)-1],
		append(bytes.Clone(le), 0x00, 0xd8), // unpaired surrogate
		append(bytes.Clone(le), unmarked("Mug,4\n", binary.BigEndian)...),
	} {
		if _, err := Parse(data, "stock.csv"); err == nil || !strings.Contains(err.Error(), "UTF-16") {
			t.Errorf("read %q without an encoding error: %v", data, err)
		}
	}
}

// Deleting a row can expose bytes that are special only at the start of a file.
// The separator and even the encoding can stay the same while a value is lost.
func TestCheckFirstRowAfterDelete(t *testing.T) {
	for _, first := range []string{"\ufeffblue", "PK\x03\x04blue"} {
		f, err := Parse([]byte("Item,Qty\n"+first+",4\nBowl,17\n"), "stock.csv")
		if err != nil {
			t.Fatal(err)
		}
		wb := f.Editing("stock")
		trail := f.Trail()
		trail.Lines(false, 1, -1)
		out, _, err := Encode(2, 2, func(r, c int) (grid.Cell, grid.Format, error) {
			x := wb.Sheets[0].Get(r+1, c)
			return x, wb.FormatOf(&x), nil
		}, f.Dialect, &Origin{File: f, Rows: trail.Rows, Cols: trail.Cols}, false)
		if err != nil {
			if out != nil {
				t.Fatalf("gave %q after refusing: %v", out, err)
			}
			continue
		}
		back, err := Parse(out, "stock.csv")
		if err != nil || back.Len() != 2 || back.Row(0)[0] != first {
			t.Errorf("deletion silently damaged %q: wrote %q (%v)", first, out, err)
		}
	}
}

func TestCheckEveryFieldAfterEdit(t *testing.T) {
	// Leading whitespace can hide a number from a quick test of the first byte.
	f, err := Parse([]byte("Item,Qty\nMug,4\nBowl,17\n"), "stock.csv")
	if err != nil {
		t.Fatal(err)
	}
	s := f.Editing("stock").Sheets[0]
	out, _, err := Encode(3, 2, func(r, c int) (grid.Cell, grid.Format, error) {
		if r == 3 && c == 1 {
			return grid.Cell{Kind: grid.Text, Text: "\t42"}, grid.Format{}, nil
		}
		return s.Get(r, c), grid.Format{}, nil
	}, f.Dialect, &Origin{File: f}, false)
	if err == nil || out != nil || !strings.Contains(err.Error(), grid.CellName(3, 1)) {
		t.Errorf("text would become a number: wrote %q (%v)", out, err)
	}
}

// Put a fault in a row copied as it stood, beyond the rows used to guess
// the dialect. Trying just the newly written fields cannot find it.
func TestCheckCopiedRows(t *testing.T) {
	for _, sep := range []string{",", ";", "\t", "|"} {
		text := strings.ReplaceAll("Item,Qty\n"+strings.Repeat("Mug,4\n", 12)+"Bowl,17\n", ",", sep)
		f, err := Parse([]byte(text), "stock.csv")
		if err != nil {
			t.Fatal(err)
		}
		s := f.Editing("stock").Sheets[0]
		f.text = strings.Replace(text, "17", "71", 1)
		out, _, err := Encode(f.Len(), 2, func(r, c int) (grid.Cell, grid.Format, error) {
			if r == 2 && c == 2 {
				return grid.Cell{Kind: grid.Number, Num: 8}, grid.Format{}, nil
			}
			return s.Get(r, c), grid.Format{}, nil
		}, f.Dialect, &Origin{File: f, Rows: f.Trail().Rows}, false)
		if err == nil || out != nil || !strings.Contains(err.Error(), grid.CellName(f.Len(), 2)) {
			t.Errorf("a copied row changed with separator %q: wrote %q (%v)", sep, out, err)
		}
	}
}
