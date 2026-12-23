package xlsx

import (
	"bytes"
	"errors"
	"io"
	"testing"
	"testing/iotest"
)

func TestReadAhead(t *testing.T) {
	text := make([]byte, 9*aheadSize+77)
	for i := range text {
		text[i] = byte(i * i >> 7)
	}
	broken := errors.New("broken")
	for _, n := range []int{0, 1, aheadSize - 1, aheadSize, aheadSize + 1, len(text)} {
		for _, fails := range []bool{false, true} {
			var r io.Reader = bytes.NewReader(text[:n])
			if fails {
				r = io.MultiReader(r, iotest.ErrReader(broken))
			}
			a := readAhead(r)
			got, err := io.ReadAll(a)
			if !bytes.Equal(got, text[:n]) || fails != (err == broken) || !fails && err != nil {
				t.Errorf("%d bytes, fails %v: %d read, %v", n, fails, len(got), err)
			}
			if _, again := a.Read(make([]byte, 1)); again == nil {
				t.Error("no error once at the end")
			}
			a.Close()
		}
	}
	// Given up halfway, it ends.
	a := readAhead(bytes.NewReader(text))
	io.ReadFull(a, make([]byte, 10))
	a.Close()
}
