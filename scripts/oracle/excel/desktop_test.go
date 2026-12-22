package excel

import (
	"context"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"strings"
	"testing"
	"time"
)

// fakeExcel stands in for desktop Excel: it knows the alerts, the workbooks
// open, and what it is told to do wrong.
type fakeExcel struct {
	alerts  bool
	open    []string
	other   bool   // someone opens a workbook while ours opens
	fail    string // the step that fails: open, edit
	block   string // the step that never answers
	scripts []string
}

var openLine, closeLine = regexp.MustCompile(`open workbook workbook file name ".*/(in-[^"]+)"`), regexp.MustCompile(`in \{"([^"]+)", "([^"]+)"\}`)

func (f *fakeExcel) exec(ctx context.Context, script string) (string, error) {
	f.scripts = append(f.scripts, script)
	if strings.Contains(script, "count of workbooks") && !strings.Contains(script, "open workbook") {
		return map[bool]string{true: "0", false: "1"}[len(f.open) == 0], nil
	}
	step, out := "edit", "said"
	if m := openLine.FindStringSubmatch(script); m != nil {
		step = "open"
		if f.fail != step {
			f.open = append(f.open, m[1])
		}
		if out = "true 1"; f.other {
			f.open, out = append([]string{"Someone's.xlsx"}, f.open...), "true 2"
		}
	} else if m := closeLine.FindStringSubmatch(script); m != nil {
		step = "close"
		var left []string
		for _, n := range f.open {
			if n != m[1] && n != m[2] {
				left = append(left, n)
			}
		}
		f.open = left
	}
	// What the script does to the alerts, in the order it says so.
	sets := regexp.MustCompile(`set display alerts to (true|false)`).FindAllStringSubmatch(script, -1)
	if len(sets) != 3 || sets[0][1] != "false" || strings.Contains(script, "\nreturn") && !strings.HasSuffix(script, "\nreturn res\nend tell\nend timeout\n") {
		return "", errors.New("the alerts are not set back whatever happens")
	}
	f.alerts = false
	if f.block == step {
		<-ctx.Done()
		return "", ctx.Err()
	}
	if f.fail == step {
		f.alerts = sets[1][1] == "true" // on error
		return "", errors.New("Microsoft Excel got an error")
	}
	f.alerts = sets[2][1] == "true"
	if step == "edit" {
		if m := regexp.MustCompile(`filename "([^"]+/out-[^"]+)"`).FindStringSubmatch(script); m != nil {
			os.WriteFile(m[1], []byte("saved"), 0o644)
		}
	}
	return out, nil
}

// TestDesktopLeavesExcelAsItWas: whatever goes wrong, Excel's alerts are set
// back, its workbooks are closed and nobody else's is touched.
func TestDesktopLeavesExcelAsItWas(t *testing.T) {
	for name, c := range map[string]struct {
		f    fakeExcel
		want error
		left int
	}{
		"all well":                 {fakeExcel{}, nil, 0},
		"it does not open":         {fakeExcel{fail: "open"}, ErrRefused, 0},
		"an edit fails":            {fakeExcel{fail: "edit"}, errors.New("got an error"), 0},
		"someone opens a workbook": {fakeExcel{other: true}, ErrBusy, 1},
		"someone had one open":     {fakeExcel{open: []string{"Someone's.xlsx"}}, ErrBusy, 1},
	} {
		for _, alerts := range []bool{true, false} {
			f := c.f
			f.alerts = alerts
			d := &Desktop{Timeout: time.Second, Exec: f.exec, box: t.TempDir(), alerts: map[bool]string{true: "true", false: "false"}[alerts]}
			saved, res, err := d.Edit("a.xlsx", []byte("x"), "set x to 1", "")
			switch {
			case c.want == nil:
				if err != nil || string(saved) != "saved" || res != "said" {
					t.Errorf("%s: %q, %q, %v", name, saved, res, err)
				}
			case !errors.Is(err, c.want) && (err == nil || !strings.Contains(err.Error(), c.want.Error())):
				t.Errorf("%s: %v, want %v", name, err, c.want)
			}
			if f.alerts != alerts {
				t.Errorf("%s: the alerts were %v and are %v", name, alerts, f.alerts)
			}
			if len(f.open) != c.left || c.left == 1 && f.open[0] != "Someone's.xlsx" {
				t.Errorf("%s: left open: %q", name, f.open)
			}
			for _, s := range f.scripts {
				if regexp.MustCompile(`(work)?book \d|active workbook|Someone`).MatchString(s) {
					t.Errorf("%s: a workbook not named as ours: %s", name, s)
				}
			}
			if left, _ := filepath.Glob(filepath.Join(d.box, "*")); len(left) > 0 {
				t.Errorf("%s: files left: %q", name, left)
			}
		}
	}
}

// TestScriptOutlivesItsCaller: a script the oracle stops waiting for still
// runs to its end, where it sets Excel's alerts back.
func TestScriptOutlivesItsCaller(t *testing.T) {
	if _, err := exec.LookPath("osascript"); err != nil {
		t.Skip("no osascript here")
	}
	file := filepath.Join(t.TempDir(), "done")
	ctx, cancel := context.WithTimeout(context.Background(), 100*time.Millisecond)
	defer cancel()
	if _, err := osascript(ctx, "delay 0.5\ndo shell script \"touch '"+file+"'\""); !errors.Is(err, context.DeadlineExceeded) {
		t.Fatalf("%v", err)
	}
	for range 100 {
		if _, err := os.Stat(file); err == nil {
			return
		}
		time.Sleep(100 * time.Millisecond)
	}
	t.Error("the script was stopped")
}

// TestAppleScriptGivesUp: its own limit is a blocked call, not a refused file.
func TestAppleScriptGivesUp(t *testing.T) {
	d := &Desktop{Timeout: time.Second, box: t.TempDir(), alerts: "true", Exec: func(_ context.Context, s string) (string, error) {
		if strings.Contains(s, "open workbook") {
			return "", errors.New("Microsoft Excel got an error: AppleEvent timed out. (-1712)")
		}
		return "0", nil
	}}
	if _, _, err := d.Edit("a.xlsx", nil, "", ""); !errors.Is(err, ErrBlocked) || errors.Is(err, ErrRefused) {
		t.Error(err)
	}
	if _, err := os.Stat(d.mark()); err != nil {
		t.Error("nothing tells the next run that the alerts are off")
	}
}

// TestDesktopBlocked: a call Excel never answers leaves the alerts off, and
// its error says so; nothing more is asked.
func TestDesktopBlocked(t *testing.T) {
	for _, step := range []string{"open", "edit"} {
		f := fakeExcel{alerts: true, block: step}
		d := &Desktop{Timeout: 50 * time.Millisecond, Exec: f.exec, box: t.TempDir(), alerts: "true"}
		_, _, err := d.Edit("a.xlsx", []byte("x"), "", "")
		if !errors.Is(err, ErrBlocked) || !strings.Contains(err.Error(), "alerts are off until it answers") {
			t.Errorf("%s: %v", step, err)
		}
		if n := map[string]int{"open": 2, "edit": 3}[step]; len(f.scripts) != n {
			t.Errorf("%s: %d calls, want %d", step, len(f.scripts), n)
		}
	}
}
