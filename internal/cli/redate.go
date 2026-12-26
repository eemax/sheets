package cli

import (
	"errors"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

func (a *app) redateCmd() *cobra.Command {
	months := 0
	cmd := &cobra.Command{
		Use:   "redate <file> <sheet>",
		Short: "Move the dates written in a sheet's rules by whole months",
		Long: `Move the dates written in a sheet's validations and conditional formats by
whole months, for a month's or quarter's sheet copied from the one before:

  sheets sheet copy book.xlsx March April
  sheets sheet redate book.xlsx April --months 1     # 1 to 31 March → 1 to 30 April

The last day of a month becomes the last of the other, and a message that
names the month (in English or Swedish) names the new one. Only the rules of
that month or quarter move: one that names other days (hired since 2020) is
listed and stays, as do cells, and rules that read a cell for their date.`,
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := xlsxOnly(args[0], "it holds no rules"); err != nil {
				return err
			}
			if months == 0 || months < -1200 || months > 1200 {
				return errors.New("give --months: how many months on (1, 3, 12), or back (-1)")
			}
			res, err := xlsx.Redate(args[0], args[1], months, a.dryRun)
			if err != nil {
				return err
			}
			a.trackBytes(args[0], res.Before, res.After)
			for _, r := range res.Rules {
				a.gave(res.Sheet, r.Range)
			}
			if a.json {
				out := map[string]any{"file": args[0], "sheet": res.Sheet, "rules": res.Rules}
				if len(res.Messages) > 0 {
					out["messages"] = res.Messages
				}
				if len(res.Left) > 0 {
					out["rules_left"] = res.Left
				}
				if len(res.Says) > 0 {
					out["messages_left"] = res.Says
				}
				if a.dryRun {
					out["dry_run"] = true
				}
				return a.printJSON(out)
			}
			a.printDryRun()
			for _, r := range res.Rules {
				a.say(false, "%s!%s: %s → %s\n", grid.QuoteSheet(res.Sheet), r.Range, r.Was, r.Now)
			}
			for _, r := range res.Left {
				a.printf("%s!%s: %s stays, not of the dates moved\n", grid.QuoteSheet(res.Sheet), r.Range, r.Was)
			}
			for _, r := range res.Messages {
				a.say(false, "%s!%s: message %q → %q\n", grid.QuoteSheet(res.Sheet), r.Range, r.Was, r.Now)
			}
			for _, t := range res.Says {
				a.printf("note: a message still says %q: sheets validate gives it another (--prompt, --error)\n", t)
			}
			return nil
		},
	}
	cmd.Flags().IntVar(&months, "months", 0, "months to move the dates by; negative for back")
	return cmd
}
