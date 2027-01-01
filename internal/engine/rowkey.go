package engine

import (
	"encoding/binary"
	"math"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// CellKey is the key UNIQUE gives a known value, independent of its
// display. A blank has the empty key; 0, FALSE and "" each have their own.
func CellKey(c *grid.Cell) string {
	if c == nil {
		return ""
	}
	var v Value
	switch c.Kind {
	case grid.Number:
		v = num(c.Num)
	case grid.Text:
		v = str(c.Text)
	case grid.Bool:
		v = boolean(c.Bool)
	case grid.Picture:
		return "p" + c.Text
	case grid.Error:
		v = errv(c.Text)
	}
	k, _ := valueKeys(v)
	return k
}

// IsTextKey tells whether a CellKey is a text's.
func IsTextKey(k string) bool { return strings.HasPrefix(k, "t") }

// UniqueTextKey gives SQL the same equality as UNIQUE. A pair that depends on
// the system Excel runs on stays distinct, as it does in an edit.
func UniqueTextKey(text string) string {
	k, _ := textKeys(text)
	return k
}

// valueKeys gives a key shared by equal values, and another shared by
// values that may be equal. Numbers count to the last bit (+0 and -0
// are one). Each error is a value of its own.
func valueKeys(v Value) (sure, maybe string) {
	switch v.Kind {
	case Number:
		var b [9]byte
		b[0] = 'n'
		binary.LittleEndian.PutUint64(b[1:], math.Float64bits(v.Num+0))
		sure = string(b[:])
	case Text:
		k, m := textKeys(v.Str)
		sure = "t" + k
		if k != m {
			return sure, "t" + m
		}
	case Bool:
		if v.Bool {
			sure = "1"
		} else {
			sure = "0"
		}
	case Error:
		sure = "!" + v.Str
	}
	return sure, sure
}

// RowKey frames each field by its byte length. No character, including
// NUL or a type mark, can move from one field to the next.
func RowKey(fields ...string) string {
	var b strings.Builder
	for _, k := range fields {
		addField(&b, k)
	}
	return b.String()
}

func addField(b *strings.Builder, k string) {
	var size [binary.MaxVarintLen64]byte
	n := binary.PutUvarint(size[:], uint64(len(k)))
	b.Write(size[:n])
	b.WriteString(k)
}
