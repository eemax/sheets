package input

import (
	"bytes"
	"fmt"
	"unicode/utf8"

	"golang.org/x/text/encoding/unicode"
)

// UnmarkedOrder looks for ASCII characters (including the marks between
// rows and fields) with their zero bytes on one side. A single zero says
// too little. The odd character of another script may have its low byte
// zero too, but the marks must agree. Never fall back to single bytes:
// CR and LF would become two row ends with a zero between them.
func UnmarkedOrder(data []byte) string {
	if len(data)%2 != 0 {
		return ""
	}
	var ascii, marks [2]int
	var control [2]bool
	for i := 0; i < len(data); i += 2 {
		a, b := data[i], data[i+1]
		if a == 0 && b == 0 {
			return "" // a NUL in either order; possibly UTF-32
		}
		side := 0
		if a == 0 {
			a, b, side = b, a, 1
		}
		if b != 0 || a >= utf8.RuneSelf {
			continue
		}
		switch a {
		case ',', ';', '\t', '|', '\r', '\n':
			marks[side]++
		default:
			if a < ' ' || a == 0x7f {
				control[side] = true
				continue
			}
		}
		ascii[side]++
	}
	for side, enc := range []string{"utf-16le", "utf-16be"} {
		if !control[side] && ascii[side] >= 2 && ascii[side] > 2*ascii[1-side] && marks[1-side] == 0 &&
			(marks[side] > 0 || ascii[side] == len(data)/2) {
			return enc
		}
	}
	return ""
}

// tableBytes decodes UTF-16 before looking for field or row boundaries.
// The decoder replaces broken characters, so verify the original bytes.
func tableBytes(data []byte) ([]byte, error) {
	var enc string
	switch {
	case bytes.HasPrefix(data, []byte{0xff, 0xfe}):
		enc, data = "utf-16le", data[2:]
	case bytes.HasPrefix(data, []byte{0xfe, 0xff}):
		enc, data = "utf-16be", data[2:]
	case bytes.IndexByte(data, 0) >= 0:
		enc = UnmarkedOrder(data)
		if enc == "" {
			return nil, fmt.Errorf("zero bytes but no clear UTF-16 byte order: save the input as UTF-8 or UTF-16 with a byte order mark")
		}
	default:
		return data, nil
	}
	order := unicode.LittleEndian
	if enc == "utf-16be" {
		order = unicode.BigEndian
	}
	codec := unicode.UTF16(order, unicode.IgnoreBOM)
	text, err := codec.NewDecoder().Bytes(data)
	if err != nil {
		return nil, err
	}
	if again, err := codec.NewEncoder().Bytes(text); err != nil || !bytes.Equal(again, data) {
		return nil, fmt.Errorf("broken UTF-16 input: save it as UTF-8")
	}
	return text, nil
}
