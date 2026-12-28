package cli

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/spf13/cobra"
)

// requestedJSON also works when finding the command or parsing its flags
// failed before Cobra got as far as --json.
func requestedJSON(args []string) bool {
	want := false
	for _, v := range args {
		switch {
		case v == "--":
			return want
		case v == "--json":
			want = true
		case strings.HasPrefix(v, "--json="):
			if b, err := strconv.ParseBool(v[len("--json="):]); err == nil {
				want = b
			}
		}
	}
	return want
}

// execute keeps a misspelled subcommand from falling through to help
// (a success in Cobra), leaving a bare group and --help alone.
func execute(root *cobra.Command, args []string) error {
	args = negatives(root, args)
	if cmd, rest, err := root.Find(args); err == nil && cmd != root && cmd.HasSubCommands() {
		for _, word := range rest {
			if !strings.HasPrefix(word, "-") {
				return fmt.Errorf("unknown %s command %q. Choose one of %s", cmd.Name(), word, subNames(cmd))
			}
		}
	}
	root.SetArgs(args)
	cmd, err := root.ExecuteC()
	if err == nil || cmd == nil {
		return err
	}
	switch {
	case cmd == root && strings.HasPrefix(err.Error(), "unknown command"):
		return fmt.Errorf("%w. Choose one of %s", err, subNames(root))
	case strings.Contains(err.Error(), "arg(s)") && strings.Contains(err.Error(), "received"):
		if cmd.Name() == "fmt" && cmd.Flags().NArg() > 1 {
			return fmt.Errorf("%w. To format one sheet use sheets fmt %s --sheet %s", err, fileArgument(cmd.Flags().Arg(0)), shellQuote(cmd.Flags().Arg(1)))
		}
		return fmt.Errorf("%w. Usage: %s", err, cmd.UseLine())
	}
	return err
}
