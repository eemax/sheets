package cli

import (
	"fmt"
	"io"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/spf13/cobra"
)

// What a command is given and cannot use, it refuses, saying why: ignored
// in silence, it reads as done.

// idle refuses the flags given among names, which do nothing: why ends the
// sentence ("does nothing with --list").
func idle(cmd *cobra.Command, why string, names ...string) error {
	var given []string
	for _, n := range names {
		if cmd.Flags().Changed(n) {
			given = append(given, "--"+n)
		}
	}
	switch len(given) {
	case 0:
		return nil
	case 1:
		return fmt.Errorf("%s does nothing %s", given[0], why)
	}
	return fmt.Errorf("%s do nothing %s", strings.Join(given, " and "), why)
}

// oneOf refuses more than one of the flags among names.
func oneOf(cmd *cobra.Command, names ...string) error {
	var given []string
	for _, n := range names {
		if cmd.Flags().Changed(n) {
			given = append(given, "--"+n)
		}
	}
	if len(given) > 1 {
		return fmt.Errorf("%s do different things: give one", strings.Join(given, " and "))
	}
	return nil
}

// atLeast refuses a count below least.
func atLeast(cmd *cobra.Command, least int, names ...string) error {
	for _, n := range names {
		if v, err := cmd.Flags().GetInt(n); err == nil && v < least {
			return fmt.Errorf("--%s %d: give %d or more", n, v, least)
		}
	}
	return nil
}

// jsonForm refuses --json beside another --format. A batch prints JSON of
// its own choosing, so there --format is not a contradiction.
func (a *app) jsonForm(cmd *cobra.Command, format string) error {
	if a.json && !a.batch && cmd.Flags().Changed("format") && format != "json" {
		return fmt.Errorf("--json and --format %s ask for two forms: give one", format)
	}
	return nil
}

// fits checks a block against the range it is to go to: one cell is where
// it starts; a larger range must be its size, whole columns its width and
// whole rows its height.
func fits(sheet string, at *grid.Range, rows, cols int) error {
	if at == nil || at.Rows() == 1 && at.Cols() == 1 {
		return nil
	}
	down, across := at.R2 == grid.MaxRows, at.C2 == grid.MaxCols
	if (down || at.Rows() == rows) && (across || at.Cols() == cols) {
		return nil
	}
	name, size := grid.FormatRef(sheet, *at), plural(at.Rows(), "row")+" × "+plural(at.Cols(), "col")
	switch {
	case down:
		name, size = lineRef(sheet, at.C1, at.C2, true), plural(at.Cols(), "col")+" wide"
	case across:
		name, size = lineRef(sheet, at.R1, at.R2, false), plural(at.Rows(), "row")+" high"
	}
	exact := grid.Range{R1: at.R1, C1: at.C1, R2: at.R1 + rows - 1, C2: at.C1 + cols - 1}
	return fmt.Errorf("%s is %s, but there are %s × %s to write: give the first cell (%s), or the range they fill (%s)",
		name, size, plural(rows, "row"), plural(cols, "col"), grid.CellName(at.R1, at.C1), exact)
}

// heard notes whether what it reads was read.
type heard struct {
	r    io.Reader
	read bool
}

func (h *heard) Read(p []byte) (int, error) {
	h.read = true
	return h.r.Read(p)
}
