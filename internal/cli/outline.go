package cli

import (
	"errors"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/spf13/cobra"
)

// groupCmds adds the commands that group rows or columns and fold the groups.
func (a *app) groupCmds(parent *cobra.Command, cols bool, word string) {
	// on opens the file, reads the lines, and says what fn did with them.
	on := func(file, spec string, fn func(ed book.Editor, sheet string, from, to int) (book.GroupResult, string, error)) error {
		return a.edit(file, false, func(ed book.Editor, res *structResult) error {
			sheet, from, to, err := lineSpec(ed.Workbook(), spec, cols)
			if err != nil {
				return err
			}
			g, done, err := fn(ed, sheet, from, to)
			if err != nil {
				return err
			}
			res.Done, res.look = done, len(g.Notes) > 0 || g.Hidden != "" || strings.Contains(done, " beside, which make ")
			for _, n := range g.Notes {
				res.Done += "; " + n
			}
			return nil
		})
	}
	sides := [2]string{"above", "below"}
	if cols {
		sides = [2]string{"left", "right"}
	}
	var fold bool
	var summary string
	group := &cobra.Command{
		Use:   "group <file> <" + word + "s>",
		Short: "Group " + word + "s, so they can be folded away",
		Long: fmt.Sprintf(`Group %[1]ss, as Data > Group in Excel does. %[1]ss in a group already go one level
deeper (seven at most). The %[1]s that sums a group up, which carries its button,
is the one %[2]s it; --summary %[3]s puts it %[3]s, for every group of the sheet.`,
			word, map[bool]string{true: "right of", false: "below"}[cols], sides[0]),
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			var before *bool
			switch strings.ToLower(summary) {
			case "":
			case sides[0]:
				before = new(bool)
				*before = true
			case sides[1]:
				before = new(bool)
			default:
				return fmt.Errorf("--summary is %s or %s, not %q", sides[0], sides[1], summary)
			}
			return on(args[0], args[1], func(ed book.Editor, sheet string, from, to int) (book.GroupResult, string, error) {
				g, err := ed.Group(sheet, cols, from, to, before)
				if err != nil {
					return g, "", err
				}
				done := fmt.Sprintf("grouped %s", lineRef(sheet, from, to, cols))
				if g.Level > 1 {
					done += fmt.Sprintf(" (level %d)", g.Level)
				}
				if fold {
					f, err := ed.Fold(sheet, cols, from, to, true)
					if err != nil {
						return g, "", err
					}
					g.Notes = append(g.Notes, f.Notes...)
					done += ", folded"
					if own := grid.LineText(cols, from, to); len(f.Groups) != 1 || f.Groups[0] != own {
						done += " with the " + word + "s beside, which make one group of " + strings.Join(f.Groups, ", ")
						if len(f.Groups) > 1 {
							done = strings.Replace(done, "one group of", "the groups", 1)
						}
					}
					done += buttonAt(f, word)
				}
				return g, done, nil
			})
		},
	}
	group.Flags().BoolVar(&fold, "fold", false, "fold the group away at once")
	group.Flags().StringVar(&summary, "summary", "", "where the sheet's groups are summed up: "+sides[0]+" or "+sides[1])
	ungroup := &cobra.Command{
		Use:   "ungroup <file> <" + word + "s>",
		Short: "Take " + word + "s out of their group, one level up",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			return on(args[0], args[1], func(ed book.Editor, sheet string, from, to int) (book.GroupResult, string, error) {
				g, err := ed.Ungroup(sheet, cols, from, to)
				if err != nil {
					return g, "", err
				}
				done := "ungrouped " + lineRef(sheet, from, to, cols)
				if g.Level > 0 {
					done += fmt.Sprintf(" (still in a group, level %d)", g.Level)
				}
				if g.Hidden != "" {
					show := fmt.Sprintf("sheets view %s %s --show %s", shellQuote(args[0]), shellQuote(grid.QuoteSheet(sheet)), grid.LineText(cols, from, to))
					done += fmt.Sprintf("; still hidden, as in Excel: %s (%s)", g.Hidden, show)
					a.offers = append(a.offers, toFinish{"still hidden, as in Excel: " + g.Hidden, show})
				}
				return g, done, nil
			})
		},
	}
	folding := func(verb string, fold bool, short string) *cobra.Command {
		return &cobra.Command{
			Use:   verb + " <file> <" + word + "s>",
			Short: short,
			Args:  cobra.ExactArgs(2),
			RunE: func(cmd *cobra.Command, args []string) error {
				return on(args[0], args[1], func(ed book.Editor, sheet string, from, to int) (book.GroupResult, string, error) {
					g, err := ed.Fold(sheet, cols, from, to, fold)
					if err != nil {
						return g, "", err
					}
					if len(g.Groups) == 0 {
						return g, "", errors.New("no group there")
					}
					done := verb + "ed "
					for i, r := range g.Groups {
						if i > 0 {
							done += ", "
						}
						done += grid.QuoteSheet(sheet) + "!" + r
					}
					if fold {
						done += buttonAt(g, word)
					}
					return g, done, nil
				})
			},
		}
	}
	parent.AddCommand(group, ungroup,
		folding("fold", true, "Fold the groups "+word+"s are in: their "+word+"s are hidden"),
		folding("unfold", false, "Open folded groups again"))
}

// buttonAt says which line opens a folded group again.
func buttonAt(g book.GroupResult, word string) string {
	if g.Button == "" {
		return ""
	}
	return " (its + is at " + word + " " + g.Button + ")"
}

// groupInfo is a group of rows or columns, for the JSON of what reads a file.
type groupInfo struct {
	Rows   string `json:"rows,omitempty"` // 3:8
	Cols   string `json:"cols,omitempty"` // B:D
	Level  int    `json:"level"`
	Folded bool   `json:"folded,omitempty"` // its lines are hidden
	Shown  string `json:"shown,omitempty"`  // but these
	text   string
	lines  grid.Run
}

// groupsOf lists the groups that reach into a range: rows', then columns'.
func groupsOf(s *grid.Sheet, rg grid.Range) []groupInfo {
	var out []groupInfo
	for _, cols := range []bool{false, true} {
		lo, hi := rg.R1, rg.R2
		if cols {
			lo, hi = rg.C1, rg.C2
		}
		for _, g := range s.Groups(cols) {
			if g.To < lo || g.From > hi {
				continue
			}
			gi := groupInfo{Level: g.Level, Folded: g.Folded || g.Within, text: g.String(), lines: grid.Run{From: g.From, To: g.To}}
			if cols {
				gi.Cols = g.Lines()
			} else {
				gi.Rows = g.Lines()
			}
			var shown []string
			for _, r := range g.Shown {
				shown = append(shown, grid.LineText(cols, r.From, r.To))
			}
			gi.Shown = strings.Join(shown, ", ")
			out = append(out, gi)
		}
	}
	return out
}

// hiddenAndGrouped says which rows and columns are hidden and which are
// grouped; those hidden as their group is folded are named with it alone.
func hiddenAndGrouped(rows, cols []string, groups []groupInfo) []string {
	var out []string
	for i, runs := range [][]string{rows, cols} {
		word := [2]string{"rows", "columns"}[i]
		var hidden, grouped []string
		var folded []grid.Run
		for _, g := range groups {
			if (g.Cols != "") != (i == 1) {
				continue
			}
			grouped = append(grouped, g.text)
			if g.Folded {
				folded = append(folded, g.lines)
			}
		}
		for _, r := range runs {
			lo, hi, _ := strings.Cut(r, ":")
			if hi == "" {
				hi = lo
			}
			at := func(s string) int {
				if i == 1 {
					n, _ := grid.ColIndex(s)
					return n
				}
				n, _ := strconv.Atoi(s)
				return n
			}
			if !slices.ContainsFunc(folded, func(f grid.Run) bool { return f.From <= at(lo) && at(hi) <= f.To }) {
				hidden = append(hidden, r)
			}
		}
		if len(hidden) > 0 {
			out = append(out, "hidden "+word+" "+listRuns(hidden))
		}
		if len(grouped) > 0 {
			out = append(out, "grouped "+word+" "+listRuns(grouped))
		}
	}
	return out
}
