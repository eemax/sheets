package sheets

import (
	"os"
	"testing"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// The tests here compare answers, many at once: no limit of time is to have a
// part in them.
func TestMain(m *testing.M) {
	xlsx.Patient()
	fault.Loud(true)                         // else a panic would pass for a refusal
	if os.Getenv("SHEETS_TEST_MAIN") != "" { // the command line itself, for a test that starts it (TestSameness)
		os.Exit(cli.Main(os.Args[1:], os.Stdin, os.Stdout, os.Stderr))
	}
	os.Exit(xlsxtest.OwnCache(m.Run))
}
