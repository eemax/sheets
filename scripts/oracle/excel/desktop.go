package excel

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"strings"
	"sync"
	"syscall"
	"time"
)

// Desktop drives Excel for Mac by AppleScript. It works on copies in
// Excel's own container (a file anywhere else can raise a dialog asking for
// access, which blocks every later call), opens Excel in the background,
// closes only what it opened, and quits only an Excel it started.
type Desktop struct {
	Timeout time.Duration // for each call; a call that takes longer is reported as blocked
	Source  Source
	// Exec runs an AppleScript: osascript, or a test's stand-in.
	Exec    func(ctx context.Context, script string) (string, error)
	box     string
	started bool
	alerts  string // whether Excel showed its alerts when this run came: true or false
	mu      sync.Mutex
	open    []string // the workbooks this run has open now, for a run that is stopped
}

// ErrBlocked is a call Excel did not answer in time: a dialog may be open.
var ErrBlocked = errors.New("blocked: desktop Excel did not answer in time (a dialog may be open, or it is still calculating)")

// ErrBusy means someone else has a workbook open.
var ErrBusy = errors.New("desktop Excel has a workbook open that this run did not open: stopped, so as not to disturb it")

// ErrRefused is a file Excel would not open as it is: with its alerts off
// it refuses, where it would ask a person whether to repair the file.
var ErrRefused = errors.New("refused: Excel would not open the file as it is (it would ask a person to repair it)")

// NewDesktop starts Excel if it is not running, and asks what it is.
func NewDesktop() (*Desktop, error) {
	home, err := os.UserHomeDir()
	if err != nil {
		return nil, err
	}
	d := &Desktop{Timeout: 40 * time.Second, box: filepath.Join(home, "Library/Containers/com.microsoft.Excel/Data/sheets-excel"), Exec: osascript}
	if err := os.MkdirAll(d.box, 0o755); err != nil {
		return nil, err
	}
	if exec.Command("pgrep", "-x", "Microsoft Excel").Run() != nil {
		if err := exec.Command("open", "-g", "-j", "-a", "Microsoft Excel").Run(); err != nil {
			return nil, fmt.Errorf("desktop Excel is not installed: %w", err)
		}
		d.started = true
	}
	if err := d.free(); err != nil {
		return nil, err
	}
	out, err := d.Run(`return version & " (build " & build & ")" & linefeed & (get international data type decimal separator) & (get international data type thousands separator) & linefeed & (get international data type currency_code) & linefeed & display alerts`)
	if err != nil {
		return nil, err
	}
	l := strings.Split(out, "\n")
	if len(l) != 4 {
		return nil, fmt.Errorf("desktop Excel described itself as %q", out)
	}
	d.alerts = l[3]
	switch _, err := os.Stat(d.mark()); {
	case d.alerts == "true":
		os.Remove(d.mark())
	case err == nil:
		d.alerts = "true" // it was the oracle that left them off
		if _, err := d.quiet(""); err != nil {
			return nil, err
		}
		fmt.Fprintln(os.Stderr, "an oracle run that was killed left desktop Excel's alerts off: they are on again")
	default:
		fmt.Fprintln(os.Stderr, "desktop Excel had its alerts off before this run, and keeps them so. If nothing else drives it, quit it: they are on when it starts")
	}
	loc, _ := exec.Command("defaults", "read", "-g", "AppleLocale").Output()
	d.Source = Source{App: "desktop Excel for Mac", Version: l[0], Date: time.Now().Format("2006-01-02"),
		Language: fmt.Sprintf("macOS %s, separators %s, currency %s", strings.TrimSpace(string(loc)), l[1], l[2])}
	d.stopped()
	return d, nil
}

// mark is a file that says the oracle has Excel's alerts off.
func (d *Desktop) mark() string { return filepath.Join(d.box, "alerts-off") }

// stopped has a run that is interrupted close its workbooks before it ends.
func (d *Desktop) stopped() {
	c := make(chan os.Signal, 1)
	signal.Notify(c, os.Interrupt, syscall.SIGTERM, syscall.SIGHUP)
	go func() {
		<-c
		d.mu.Lock()
		open := d.open
		d.mu.Unlock()
		if open != nil {
			if _, err := d.closeOwn(open); err != nil {
				fmt.Fprintln(os.Stderr, "stopped:", err)
			}
		}
		os.Exit(130)
	}()
}

func (d *Desktop) closeOwn(names []string) (string, error) {
	return d.quiet(fmt.Sprintf("repeat with n in {%q, %q}\nif exists workbook n then close workbook n saving no\nend repeat", names[0], names[1]))
}

// free makes sure no workbook of someone else's is open.
func (d *Desktop) free() error {
	n, err := d.Run("return count of workbooks")
	if err != nil {
		return err
	}
	if n != "0" {
		return ErrBusy
	}
	return nil
}

// osascript runs a script, and waits as long as ctx lasts. The script itself
// is never stopped, by that or by this program being killed: it sets Excel's
// alerts back at its end, once Excel answers.
func osascript(ctx context.Context, script string) (string, error) {
	c := exec.Command("osascript", "-")
	c.SysProcAttr = &syscall.SysProcAttr{Setpgid: true}
	c.Stdin = strings.NewReader(script)
	var out, errs bytes.Buffer
	c.Stdout, c.Stderr = &out, &errs
	if err := c.Start(); err != nil {
		return "", err
	}
	done := make(chan error, 1)
	go func() { done <- c.Wait() }()
	select {
	case <-ctx.Done():
		return "", ctx.Err()
	case err := <-done:
		if err == nil {
			break
		}
		return "", errors.New(strings.TrimSpace(errs.String()))
	}
	return strings.TrimSpace(out.String()), nil
}

// Run runs AppleScript lines, told to Excel.
func (d *Desktop) Run(lines string) (string, error) {
	ctx, cancel := context.WithTimeout(context.Background(), d.Timeout)
	defer cancel()
	out, err := d.Exec(ctx, "with timeout of 3600 seconds\ntell application \"Microsoft Excel\"\n"+lines+"\nend tell\nend timeout\n")
	// AppleScript gives up by itself too (-1712), after 2 minutes unless told.
	if ctx.Err() != nil || err != nil && strings.Contains(err.Error(), "-1712") {
		return "", ErrBlocked
	}
	if err != nil && strings.Contains(err.Error(), "-1743") {
		return "", fmt.Errorf("macOS does not let this program control Excel (System Settings, Privacy & Security, Automation): %w", err)
	}
	return out, err
}

// quiet runs lines with Excel's alerts off, and sets them back as they were
// whether the lines succeed or fail. They leave their answer in res, and
// must not return. When a call is blocked, or this program killed, the script
// goes on and sets them back once Excel answers; should the script be killed
// too, mark tells the next run.
func (d *Desktop) quiet(lines string) (string, error) {
	if d.alerts == "true" {
		if err := os.WriteFile(d.mark(), nil, 0o644); err != nil {
			return "", err
		}
	}
	out, err := d.Run(fmt.Sprintf(`set display alerts to false
set res to ""
try
%s
on error m number n
set display alerts to %s
error m number n
end try
set display alerts to %[2]s
return res`, lines, d.alerts))
	if errors.Is(err, ErrBlocked) {
		return out, fmt.Errorf("%w. Its alerts are off until it answers, then go back as they were; close the workbook this opened then", err)
	}
	os.Remove(d.mark())
	return out, err
}

// Edit opens a copy of a workbook, runs AppleScript lines on it (the
// workbook is wb; text put in res comes back), calculates, and gives the
// file Excel saves. pdf, when not "", is where to write the workbook as a PDF.
func (d *Desktop) Edit(name string, data []byte, lines, pdf string) (saved []byte, res string, err error) {
	if err := d.free(); err != nil {
		return nil, "", err
	}
	in, out, print := filepath.Join(d.box, "in-"+name), filepath.Join(d.box, "out-"+name), filepath.Join(d.box, "print-"+name+".pdf")
	defer func() {
		for _, f := range []string{in, out, print} {
			os.Remove(f)
		}
	}()
	if err := os.WriteFile(in, data, 0o644); err != nil {
		return nil, "", err
	}
	// Excel may be someone's: from here on only the workbooks named here are
	// touched, whatever else opens meanwhile.
	opened, kept := "in-"+name, "out-"+name
	d.mu.Lock()
	d.open = []string{opened, kept}
	d.mu.Unlock()
	defer func() {
		defer func() {
			d.mu.Lock()
			d.open = nil
			d.mu.Unlock()
		}()
		if errors.Is(err, ErrBlocked) {
			return // Excel is busy: another call would only wait as long again
		}
		if _, e := d.closeOwn([]string{opened, kept}); e != nil && err == nil {
			err = e
		}
	}()
	n, err := d.quiet(fmt.Sprintf(`open workbook workbook file name %q update links do not update links
set res to (exists workbook %q) & " " & (count of workbooks) as text`, in, opened))
	if errors.Is(err, ErrBlocked) {
		return nil, "", err
	}
	if err != nil {
		return nil, "", fmt.Errorf("%w: %v", ErrRefused, err)
	}
	switch {
	case !strings.HasPrefix(n, "true"):
		return nil, "", fmt.Errorf("%w: nothing opened", ErrRefused)
	case n != "true 1":
		return nil, "", ErrBusy
	}
	body := fmt.Sprintf("set wb to workbook %q\n%s\ncalculate full\nsave workbook as workbook %[1]q filename %[3]q file format Excel XML file format\n", opened, lines, out)
	if pdf != "" {
		body += fmt.Sprintf("save workbook as workbook %q filename %q file format PDF file format\n", kept, print)
	}
	if res, err = d.quiet(body); err != nil {
		return nil, "", err
	}
	if pdf != "" {
		p, err := os.ReadFile(print)
		if err != nil {
			return nil, res, fmt.Errorf("no PDF: %w", err)
		}
		if err := os.WriteFile(pdf, p, 0o644); err != nil {
			return nil, res, err
		}
	}
	saved, err = os.ReadFile(out)
	return saved, res, err
}

// Close quits Excel if this run started it and nothing is open in it.
func (d *Desktop) Close() error {
	if !d.started || d.free() != nil {
		return nil
	}
	_, err := d.Run("quit")
	return err
}
