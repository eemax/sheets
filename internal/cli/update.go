package cli

import (
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/update"
	"github.com/spf13/cobra"
)

// afterwards is what a run of the program ends with, once its work is done and said: the one
// line there may be on a new version, and, once a day, a look for one that goes on by itself.
// Nothing of it can fail the command.
func afterwards(args []string, code int, stderr io.Writer) {
	defer func() { recover() }()
	name := ""
	for _, a := range args { // the flags before a command have no values
		if !strings.HasPrefix(a, "-") {
			name = a
			break
		}
	}
	switch name {
	case "", "update", "version", "help", "completion", cobra.ShellCompRequestCmd, cobra.ShellCompNoDescRequestCmd:
		return
	}
	if update.Off() != "" {
		return
	}
	c := update.Running(version())
	if c.Way == update.InApp || c.Version.String() == "" {
		return
	}
	if code == 0 && name != "script" { // what a script prints is its own
		if line := update.Line(c, func() (string, string) { return oldSkill(c) }); line != "" {
			fmt.Fprintln(stderr, line)
		}
	}
	if c.Version.Released() {
		update.Start()
	}
}

type versionInfo struct {
	Version string `json:"version"`
	OS      string `json:"os"`
	Arch    string `json:"arch"`
}

func (a *app) versionCmd() *cobra.Command {
	return &cobra.Command{
		Use:   "version",
		Short: "Print the version, as --version does",
		Args:  cobra.NoArgs,
		RunE: func(cmd *cobra.Command, args []string) error {
			if a.json {
				return a.printJSON(versionInfo{version(), runtime.GOOS, runtime.GOARCH})
			}
			a.printf("sheets version %s\n", version())
			return nil
		},
	}
}

// updateInfo is what --check finds. latest, date and kind are null where it could not look.
type updateInfo struct {
	Current   string  `json:"current"`
	Latest    *string `json:"latest"`
	Date      *string `json:"date"`
	Kind      *string `json:"kind"` // ordinary or damage, of what came after current; null: nothing did
	Newer     bool    `json:"newer"`
	Command   *string `json:"command"`
	Why       string  `json:"why,omitempty"` // it could not look, or there is no command
	DailyLook bool    `json:"daily_look"`
}

type updatedInfo struct {
	Updated bool     `json:"updated"`
	From    string   `json:"from"`
	To      string   `json:"to"`
	Path    string   `json:"path"`
	Skills  []string `json:"skills,omitempty"`
	Notes   []string `json:"notes,omitempty"`
}

func (a *app) updateCmd() *cobra.Command {
	var check, off, on, look bool
	cmd := &cobra.Command{
		Use:   "update",
		Short: "Bring sheets to the latest release, or see whether there is one",
		Long: `Bring sheets, and its skill where it is installed, to the latest release:
fetched whole and checked beside the one you have, which stays until the
new one answers. Where sheets cannot do it, it prints the command that does
and changes nothing. Updating is a person's decision.

  sheets update --check    # this version, the latest, and the command; changes nothing
  sheets update
  sheets update --off      # no daily look and no line, from now on; --on

The daily look: at most once a day, after a command, sheets reads one small
file of its latest release from github.com, in the background. It sends no
account, no identifier and nothing about you, this machine or a workbook; as
with any request, GitHub sees the network address. If there is a newer
version, one line on stderr says so, at most once a day.
SHEETS_UPDATE=off turns both off too, and so does CI.`,
		Args: cobra.NoArgs,
		RunE: func(cmd *cobra.Command, args []string) error {
			switch {
			case look:
				return errors.New("--look is sheets' own, for its daily look: use --check")
			case off && on || check && (off || on):
				return errors.New("give one of --check, --off and --on")
			case off || on:
				return a.setLook(off)
			case check || a.dryRun:
				return a.checkUpdate(cmd.Context())
			}
			return a.update(cmd.Context())
		},
	}
	f := cmd.Flags()
	f.BoolVar(&check, "check", false, "say which version is the latest, and the command that updates")
	f.BoolVar(&off, "off", false, "stop the daily look for a new version, and the line on it")
	f.BoolVar(&on, "on", false, "take --off back")
	f.BoolVar(&look, "look", false, "")
	f.MarkHidden("look")
	return cmd
}

func (a *app) setLook(off bool) error {
	said := "on: sheets looks for a new version once a day (sheets update --off ends it)"
	if off {
		said = "off: sheets no longer looks for a new version, nor tells of one (sheets update --on)"
	}
	if !a.dryRun {
		if _, err := update.SetOff(off); err != nil {
			return fmt.Errorf("the setting could not be kept: %w", err)
		}
		if why := update.Off(); !off && why != "" {
			said = "on, but " + why + " still keeps it off here"
		}
	}
	if a.json {
		return a.printJSON(map[string]bool{"daily_look": !off})
	}
	a.printDryRun()
	a.printf("%s\n", said)
	return nil
}

func latest(ctx context.Context) (update.Latest, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	ctx, stop := context.WithTimeout(ctx, 20*time.Second)
	defer stop()
	return update.Read(ctx, "")
}

func updateKind(mends bool) string {
	if mends {
		return "damage"
	}
	return "ordinary"
}

func (a *app) checkUpdate(ctx context.Context) error {
	c := update.Running(version())
	out := updateInfo{Current: version(), DailyLook: update.Off() == ""}
	l, err := latest(ctx)
	if err != nil {
		out.Why = "could not look for the latest version: " + err.Error()
	} else {
		v := l.Version.String()
		out.Latest, out.Date = &v, &l.Date
		if c.Version.String() == "" {
			out.Why = "this copy does not know its own version"
		} else if out.Newer = l.NewerThan(c.Version); out.Newer {
			kind := updateKind(l.Mends(c.Version))
			out.Kind = &kind
			if cmd := c.Command(l.Version); cmd != "" {
				out.Command = &cmd
			} else if c.Way == update.InApp {
				out.Why = "this copy is part of an app, which brings its own"
			} else {
				out.Why = "this copy is in a package manager's folder: update it with that"
			}
		}
	}
	if a.json {
		return a.printJSON(out)
	}
	switch {
	case out.Latest == nil:
		a.printf("this is %s; %s\n", out.Current, out.Why)
	case out.Newer:
		about := ""
		if *out.Kind == "damage" {
			about = ", mends a fault that could damage files"
		}
		a.printf("%s is out (%s%s); this is %s\n", *out.Latest, *out.Date, about, out.Current)
		if out.Command != nil {
			a.printf("to update: %s\n", *out.Command)
		} else {
			a.printf("%s\n", out.Why)
		}
	case out.Why != "":
		a.printf("%s is the latest; %s\n", *out.Latest, out.Why)
	case out.Current == *out.Latest:
		a.printf("%s is the latest, and this is it\n", out.Current)
	default:
		a.printf("this is %s, newer than the latest release, %s\n", out.Current, *out.Latest)
	}
	if why := update.Off(); why != "" {
		a.printf("the daily look is off (%s)\n", why)
	}
	return nil
}

func (a *app) update(ctx context.Context) error {
	l, err := latest(ctx)
	if err != nil {
		return fmt.Errorf("could not look for the latest version: %w; nothing was changed", err)
	}
	c := update.Running(version())
	out := updatedInfo{From: version(), To: l.Version.String(), Path: c.Path}
	if c.Version.String() != "" && !l.NewerThan(c.Version) {
		out.To = version()
		if a.json {
			return a.printJSON(out)
		}
		if c.Version == l.Version {
			a.printf("%s is the latest, and this is it: nothing to update\n", out.From)
		} else {
			a.printf("this is %s, newer than the latest release, %s: nothing to update\n", out.From, l.Version)
		}
		return nil
	}
	if c.Linked() {
		out.Notes = append(out.Notes, c.Called+" is a link: the program updated is "+c.Path)
	}
	skills := skillsToBring()
	if c.Way == update.WithGo {
		fmt.Fprintln(a.stderr, "building "+out.To+" with go, which may take a few minutes")
	}
	d, err := c.Update(ctx, l.Version, waitFor())
	if err != nil {
		return err
	}
	out.Updated, out.To = true, d.To.String()
	if d.Already {
		out.Notes = append(out.Notes, "another sheets update did it meanwhile")
	}
	for _, s := range skills {
		if !s.pristine {
			out.Notes = append(out.Notes, fmt.Sprintf("the skill in %s was edited and is left as it is; to replace it: %s", s.root, s.command(c)))
			continue
		}
		// By the new program, which has the new words.
		by := exec.CommandContext(context.Background(), c.Path, "skill", "--install", "--replace", "--dir", filepath.Dir(s.root))
		by.Env = append(os.Environ(), "SHEETS_UPDATE=off")
		if err := by.Run(); err != nil {
			out.Notes = append(out.Notes, fmt.Sprintf("the skill in %s could not be updated; try: %s", s.root, s.command(c)))
			continue
		}
		out.Skills = append(out.Skills, s.root)
	}
	if a.json {
		return a.printJSON(out)
	}
	for _, n := range out.Notes {
		a.printf("note: %s\n", n)
	}
	for _, s := range out.Skills {
		a.printf("updated the skill in %s\n", s)
	}
	a.printf("updated sheets from %s to %s (%s)\n", out.From, out.To, out.Path)
	return nil
}
