package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/spf13/cobra"
)

type functionInfo struct {
	Name  string   `json:"name"`
	Forms []string `json:"forms"` // the ways it is called, the usual one first
}

func (a *app) functionsCmd() *cobra.Command {
	return &cobra.Command{
		Use:   "functions [word]",
		Short: "List the functions sheets calculates, with their arguments",
		Long: `List the functions whose results sheets works out, with their arguments as
Excel names them; [x] may be left out, and ... goes on. With a word, only the
functions whose name holds it.

  sheets functions
  sheets functions lookup

A formula may call any other function Excel has: it is stored as it is, and
its result is unknown until Excel has opened the file.`,
		Args: cobra.MaximumNArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			names := engine.Functions()
			if len(args) == 1 {
				word := strings.ToUpper(strings.TrimSpace(args[0]))
				names = slices.DeleteFunc(names, func(n string) bool { return !strings.Contains(n, word) })
				if len(names) == 0 {
					return fmt.Errorf("sheets calculates no function named like %q (sheets functions lists them all)", args[0])
				}
			}
			out := make([]functionInfo, len(names))
			for i, n := range names {
				out[i].Name = n
				for _, form := range engine.Signatures(n) {
					out[i].Forms = append(out[i].Forms, engine.Written(n, form))
				}
			}
			if a.json {
				return a.printJSON(out)
			}
			for _, f := range out {
				for _, form := range f.Forms {
					a.printf("%s\n", form)
				}
			}
			return nil
		},
	}
}
