package sheets

import (
	"os"
	"testing"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/xlsx"
)

// The tests here compare answers, many at once: no limit of time is to have a
// part in them.
func TestMain(m *testing.M) {
	xlsx.Patient()
	fault.Loud(true) // else a panic would pass for a refusal
	os.Exit(m.Run())
}
