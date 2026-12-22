package cli

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// What could not be searched is said, not passed over as nothing to finish.
func TestFinishNotLookedAt(t *testing.T) {
	r := &changeReport{}
	s := newSession("book.xlsx")
	bad := xlsx.OpenLines([]byte("no workbook"), nil)
	s.finish(r, bad, bad, xlsx.Added{Was: s.wasAt, Named: s.wasNamed}, nil)
	if len(r.NotLookedAt) != 1 {
		t.Fatalf("not looked at: %q", r.NotLookedAt)
	}
	var out strings.Builder
	a := &app{stdout: &out}
	if !a.printFinish(r) || !strings.HasPrefix(out.String(), "not looked at: ") {
		t.Fatalf("printed %q", out.String())
	}
}
