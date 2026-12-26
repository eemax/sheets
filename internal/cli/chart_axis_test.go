package cli

import (
	"fmt"
	"path/filepath"
	"regexp"
	"strings"
	"testing"
)

var axisSays = regexp.MustCompile(`<c:(min|max|majorUnit) val="([^"]*)"/>`)

// axesOf is what the one chart of a file says of the ends and steps of its axes.
func axesOf(t *testing.T, path string) string {
	t.Helper()
	var said []string
	rezip(t, path, func(name, part string) string {
		if strings.HasPrefix(name, "xl/charts/chart") {
			for _, m := range axisSays.FindAllStringSubmatch(part, -1) {
				said = append(said, m[1]+" "+m[2])
			}
		}
		return part
	})
	return strings.Join(said, ", ")
}

// TestBarsStandOnZero: bars and areas start at zero where Excel by itself would start them
// at 100 (asked), and nothing is said of an axis that starts there anyhow, or of a line.
func TestBarsStandOnZero(t *testing.T) {
	near, far := "M,V\na,144\nb,150\nc,160\n", "M,V\na,20\nb,150\nc,160\n"
	for _, tt := range []struct {
		cells, kind, want string
	}{
		{near, "area", "min 0, majorUnit 50"}, {near, "column", "min 0, majorUnit 50"}, {near, "bar", "min 0, majorUnit 20"}, {near, "line", "majorUnit 5"},
		{far, "area", "majorUnit 50"}, {far, "column", "majorUnit 50"},
		{"M,V\na,-144\nb,-150\nc,-160\n", "column", "max 0, majorUnit 50"},
		{"M,A,B\na,144,3\nb,150,4\nc,160,2\n", "column --stacked", "min 0, majorUnit 50"},
		{"M,A,B\na,3,144\nb,4,150\nc,2,160\n", "area --stacked", "majorUnit 50"},
	} {
		at := filepath.Join(t.TempDir(), "book.xlsx")
		if out, code := runCLI(tt.cells, "write", at, "S!A1"); code != 0 {
			t.Fatal(out)
		}
		if out, code := runCLI("", append([]string{"chart", "add", at, "S", "--title", "Near", "--type"}, strings.Fields(tt.kind)...)...); code != 0 {
			t.Fatal(out)
		}
		if got := axesOf(t, at); got != tt.want {
			t.Errorf("%s of %q: %s, want %s", tt.kind, tt.cells, got, tt.want)
		}
	}
}

// TestScatterStepsAreItsOwn: with rows out of sight, the step along x is taken from x, not
// from the hundred times larger y.
func TestScatterStepsAreItsOwn(t *testing.T) {
	at := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("X,Y\n100,9000\n200,20000\n350,31000\n420,44000\n500,49000\n", "write", at, "S!A1"); code != 0 {
		t.Fatal(out)
	}
	for _, args := range [][]string{{"chart", "add", at, "S", "--type", "scatter", "--x", "X", "--y", "Y"}, {"rows", "group", at, "S!3:4", "--fold"}} {
		if out, code := runCLI("", args...); code != 0 {
			t.Fatal(out)
		}
	}
	if got := axesOf(t, at); got != "majorUnit 200, majorUnit 20000" {
		t.Error(got)
	}
}

// TestFoldedRowsFarFromZero: rows out of sight make no axis coarser that shows numbers close
// together and far from zero: order numbers under a scatter, a level that hardly moves.
func TestFoldedRowsFarFromZero(t *testing.T) {
	cells := "Order,Net,Level\n"
	for i := range 60 {
		cells += fmt.Sprintf("%d,%d,%d\n", 100001+i, 100+37*i%800, 100000+13*i%97)
	}
	for _, words := range []string{"--type scatter --x Order --y Net", "--type line --x Order --y Level"} {
		var says []string
		for _, fold := range []bool{false, true} {
			at := filepath.Join(t.TempDir(), "book.xlsx")
			if out, code := runCLI(cells, "write", at, "S!A1"); code != 0 {
				t.Fatal(out)
			}
			if out, code := runCLI("", append([]string{"chart", "add", at, "S"}, strings.Fields(words)...)...); code != 0 {
				t.Fatal(out)
			}
			if fold {
				if out, code := runCLI("", "rows", "group", at, "S!5:9", "--fold"); code != 0 {
					t.Fatal(out)
				}
			}
			says = append(says, axesOf(t, at))
		}
		if says[0] != says[1] || !strings.Contains(says[0], "majorUnit") {
			t.Errorf("%s: %s, and with rows folded %s", words, says[0], says[1])
		}
	}
}
