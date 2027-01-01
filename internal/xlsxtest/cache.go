package xlsxtest

import (
	"fmt"
	"os"
)

// OwnCache runs a package's tests with a folder of their own for what sheets keeps between
// runs, its undo journal above all, and gives their exit code: a person's own journal would
// keep a version of every temporary workbook. A TestMain calls it
// (TestNoTestInThePersonsJournal). A test that says where, or none, still has its way.
func OwnCache(run func() int) int {
	dir, err := os.MkdirTemp("", "sheets-tests-")
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		return 2
	}
	defer os.RemoveAll(dir)
	os.Setenv("SHEETS_CACHE_DIR", dir)
	os.Setenv("SHEETS_UPDATE", "off") // no test asks the network, or is told of a new version
	for _, name := range []string{"HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"} {
		os.Setenv(name, "http://127.0.0.1:1") // nobody is there; a server of a test's own is asked directly
	}
	for _, name := range []string{"NO_PROXY", "no_proxy"} { // a machine's own exceptions would lead past it
		os.Setenv(name, "")
	}
	return run()
}
