package input

import (
	"bytes"
	"golang.org/x/text/encoding/unicode"
	"testing"
)

func TestTableUTF16(t *testing.T) {
	for _, order := range []unicode.Endianness{unicode.LittleEndian, unicode.BigEndian} {
		for _, mark := range []unicode.BOMPolicy{unicode.UseBOM, unicode.IgnoreBOM} {
			b, err := unicode.UTF16(order, mark).NewEncoder().Bytes([]byte("Key,Units\r\na,10\r\nb,20\r\n"))
			if err != nil {
				t.Fatal(err)
			}
			records, f, err := Records(b, "auto", false)
			if err != nil || f != "csv" || len(records) != 3 || records[2][1] != "20" {
				t.Fatal(records, f, err)
			}
			rows, _, err := Table(bytes.NewReader(b), "csv", false)
			if err != nil || len(rows) != 3 || rows[1][1].Num != 10 {
				t.Fatal(rows, err)
			}
			if _, _, err := Records(b[:len(b)-1], "csv", false); err == nil {
				t.Fatal("accepted broken input")
			}
		}
	}
}
