package cli

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

// requestedJSON also works when finding the command or parsing its flags
// failed before Cobra got as far as --json.
func requestedJSON(root *cobra.Command, args []string) bool {
	want := false
	var target *cobra.Command
	for i := 0; i < len(args); i++ {
		v := args[i]
		switch {
		case v == "--":
			return want
		case v == "--json":
			want = true
		case strings.HasPrefix(v, "--json="):
			if b, err := strconv.ParseBool(v[len("--json="):]); err == nil {
				want = b
			}
		case strings.HasPrefix(v, "-") && !strings.Contains(v, "=") && i+1 < len(args):
			if target == nil {
				target, _, _ = root.Find(args)
				if target == nil {
					target = root
				}
			}
			var takesValue bool
			if strings.HasPrefix(v, "--") {
				if f := target.Flag(v[2:]); f != nil {
					takesValue = f.NoOptDefVal == ""
				}
			} else if len(v) == 2 {
				if f := target.Flags().ShorthandLookup(v[1:]); f != nil {
					takesValue = f.NoOptDefVal == ""
				}
			}
			if takesValue {
				i++
			}
		}
	}
	return want
}

// execute keeps a misspelled subcommand from falling through to help
// (a success in Cobra), leaving a bare group and --help alone.
func execute(root *cobra.Command, args []string) error {
	args = negatives(root, args)
	root.InitDefaultCompletionCmd()
	root.InitDefaultHelpCmd()
	target, rest, findErr := root.Find(args)
	if findErr == nil && target.Parent() == root && target.Name() == "help" {
		target, rest, findErr = root.Find(rest)
		if findErr != nil {
			return unknownRoot(root, findErr)
		}
	}
	if findErr == nil && target != root && target.HasSubCommands() {
		for _, word := range rest {
			if word == "help" && len(rest) == 1 {
				return target.Help()
			}
			if !strings.HasPrefix(word, "-") {
				return fmt.Errorf("unknown %s command %q. Choose one of %s", target.Name(), word, subNames(target))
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
		return unknownRoot(root, err)
	case (cmd.Name() != "do" || cmd.Flags().NArg() == 0) && strings.Contains(err.Error(), "arg(s)") && strings.Contains(err.Error(), "received"):
		if cmd.Name() == "fmt" && cmd.Flags().NArg() > 1 {
			return fmt.Errorf("%w. To format one sheet use sheets fmt %s --sheet %s", err, fileArgument(cmd.Flags().Arg(0)), shellQuote(cmd.Flags().Arg(1)))
		}
		return fmt.Errorf("%w. Usage: %s", err, cmd.UseLine())
	}
	return xlsx.EntryError(cmd.Flags().Arg(0), err)
}

func unknownRoot(root *cobra.Command, err error) error {
	// Cobra may already have appended a multiline list of suggestions.
	first, _, _ := strings.Cut(err.Error(), "\n")
	return fmt.Errorf("%s. Choose one of %s", first, subNames(root))
}
