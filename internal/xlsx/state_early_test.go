package xlsx

import (
	"errors"
	"testing"
)

// A version in the middle of a run is laid down beside, perhaps before the run told how its
// file is made. One with cells typed over it is not to keep that it could not be had then.
func TestAskedBeforeTold(t *testing.T) {
	act := &State{rowless: []byte{}}
	typed := &State{quick: &quickEdit{prev: act}}
	if _, err := typed.Data(); !errors.Is(err, errThin) {
		t.Fatalf("asked before the act is done: %v", err)
	}
	if typed.err != nil {
		t.Fatalf("it keeps the error: %v", typed.err)
	}
	why := errors.New("asked again")
	act.Again(func(bool) (*State, error) { return nil, why })
	if _, err := typed.Data(); !errors.Is(err, why) {
		t.Fatalf("asked once the act is done: %v", err)
	}
}
