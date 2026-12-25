package sheets

import (
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"strings"
	"testing"
)

// Every package whose tests can write to the undo journal gives them one of their own: a
// person's would keep a version of each workbook the tests make, 20,000 of them in time.
func TestNoTestInThePersonsJournal(t *testing.T) {
	out, err := exec.Command("go", "list", "-test", "-f", `{{.ImportPath}}|{{.Dir}}|{{join .Deps " "}}`, "./...").Output()
	if err != nil {
		t.Skipf("go list: %v", err)
	}
	own := regexp.MustCompile(`xlsxtest\.OwnCache\(|os\.Setenv\("SHEETS_CACHE_DIR"`)
	journal := regexp.MustCompile(`(^| )github\.com/eemax/sheets/internal/undo( |$)`)
	found := 0
	for _, line := range strings.Split(string(out), "\n") {
		part := strings.SplitN(line, "|", 3)
		if len(part) < 3 || !strings.HasSuffix(part[0], ".test") || !journal.MatchString(part[2]) {
			continue
		}
		found++
		files, _ := filepath.Glob(filepath.Join(part[1], "*_test.go"))
		has := false
		for _, f := range files {
			b, err := os.ReadFile(f)
			if err != nil {
				t.Fatal(err)
			}
			has = has || strings.Contains(string(b), "func TestMain(") && own.Match(b)
		}
		if !has {
			t.Errorf("%s: its tests can write to the person's undo journal: give it a TestMain with xlsxtest.OwnCache", part[0])
		}
	}
	if found < 5 {
		t.Errorf("only %d packages with the journal", found)
	}
}
