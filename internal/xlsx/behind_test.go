package xlsx

import (
	"bytes"
	"errors"
	"math/rand/v2"
	"testing"
)

type stopsAt struct{ left int }

var errStops = errors.New("it is full")

func (s *stopsAt) Write(b []byte) (int, error) {
	if s.left -= len(b); s.left < 0 {
		return 0, errStops
	}
	return len(b), nil
}

func TestWriteBehind(t *testing.T) {
	rnd := rand.New(rand.NewPCG(1, 2))
	for _, size := range []int{0, 1, behindSize, behindSize + 1, 9*behindSize + 77} {
		text := make([]byte, size)
		for i := range text {
			text[i] = byte(rnd.Uint32())
		}
		var one, two bytes.Buffer
		w := writeBehind(&one, &two)
		for b := bytes.Clone(text); len(b) > 0; {
			n := min(len(b), 1+rnd.IntN(200_000))
			if _, err := w.Write(b[:n]); err != nil {
				t.Fatal(err)
			}
			clear(b[:n]) // who gave it goes on with it
			b = b[n:]
		}
		if err := w.Close(); err != nil || !bytes.Equal(one.Bytes(), text) || !bytes.Equal(two.Bytes(), text) {
			t.Errorf("%d bytes: %d and %d came through, %v", size, one.Len(), two.Len(), err)
		}
	}
	w := writeBehind(&bytes.Buffer{}, &stopsAt{behindSize})
	for range 20 {
		_, _ = w.Write(make([]byte, behindSize))
	}
	if err := w.Close(); !errors.Is(err, errStops) {
		t.Errorf("the writer's error is lost: %v", err)
	}
}
