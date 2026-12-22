package excel

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"time"
)

// Desktop drives Excel for Mac by AppleScript. It works on copies in
// Excel's own container (a file anywhere else can raise a dialog asking for
// access, which blocks every later call), opens Excel in the background,
// closes only what it opened, and quits only an Excel it started.
type Desktop struct {
	Timeout time.Duration // for each call; a call that takes longer is reported as blocked
	Source  Source
	box     string
	started bool
}

// ErrBlocked is a call Excel did not answer in time: a dialog may be open.
var ErrBlocked = errors.New("blocked: desktop Excel did not answer in time (a dialog may be open)")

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
	d := &Desktop{Timeout: 40 * time.Second, box: filepath.Join(home, "Library/Containers/com.microsoft.Excel/Data/sheets-excel")}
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
	out, err := d.Run(`return version & " (build " & build & ")" & linefeed & (get international data type decimal separator) & (get international data type thousands separator) & linefeed & (get international data type currency_code)`)
	if err != nil {
		return nil, err
	}
	l := strings.Split(out, "\n")
	if len(l) != 3 {
		return nil, fmt.Errorf("desktop Excel described itself as %q", out)
	}
	loc, _ := exec.Command("defaults", "read", "-g", "AppleLocale").Output()
	d.Source = Source{App: "desktop Excel for Mac", Version: l[0], Date: time.Now().Format("2006-01-02"),
		Language: fmt.Sprintf("macOS %s, separators %s, currency %s", strings.TrimSpace(string(loc)), l[1], l[2])}
	return d, nil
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

// Run runs AppleScript lines, told to Excel.
func (d *Desktop) Run(lines string) (string, error) {
	ctx, cancel := context.WithTimeout(context.Background(), d.Timeout)
	defer cancel()
	c := exec.CommandContext(ctx, "osascript", "-")
	c.Stdin = strings.NewReader("tell application \"Microsoft Excel\"\n" + lines + "\nend tell\n")
	var out, errs bytes.Buffer
	c.Stdout, c.Stderr = &out, &errs
	err := c.Run()
	if ctx.Err() != nil {
		return "", ErrBlocked
	}
	if err != nil {
		msg := strings.TrimSpace(errs.String())
		if strings.Contains(msg, "-1743") {
			return "", fmt.Errorf("macOS does not let this program control Excel (System Settings, Privacy & Security, Automation): %s", msg)
		}
		return "", errors.New(msg)
	}
	return strings.TrimSpace(out.String()), nil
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
	n, err := d.Run(fmt.Sprintf(`set display alerts to false
open workbook workbook file name %q update links do not update links
return count of workbooks`, in))
	if errors.Is(err, ErrBlocked) {
		return nil, "", err
	}
	if err != nil {
		return nil, "", fmt.Errorf("%w: %v", ErrRefused, err)
	}
	if n != "1" {
		return nil, "", fmt.Errorf("%w: nothing opened", ErrRefused)
	}
	defer func() {
		if _, e := d.Run(fmt.Sprintf("repeat with n in {%q, %q}\nif exists workbook n then close workbook n saving no\nend repeat", "in-"+name, "out-"+name)); e != nil && err == nil {
			err = e
		}
	}()
	body := fmt.Sprintf("set display alerts to false\nset res to \"\"\nset wb to workbook 1\n%s\ncalculate full\nsave workbook as wb filename %q file format Excel XML file format\n", lines, out)
	if pdf != "" {
		body += fmt.Sprintf("save workbook as workbook 1 filename %q file format PDF file format\n", print)
	}
	if res, err = d.Run(body + "return res"); err != nil {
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
