package cli

import (
	"cmp"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/claim"
	"github.com/spf13/cobra"
)

// The skill follows the Agent Skills format (agentskills.io): a folder named
// after it, holding SKILL.md (frontmatter, then instructions) and
// references/ with one file per topic of the guide, which SKILL.md tells
// the agent when to read. Clients load the frontmatter at startup, SKILL.md
// when a task needs it, and a reference when the instructions point there.

const skillName = "sheets"

// skillFront is SKILL.md's frontmatter. It holds only the specification's
// fields, so the skill loads in every client (claude.ai uploads refuse any
// other key), and plain one-line values (no ": ", " #" or "---" in them),
// which every YAML parser reads alike.
const skillFront = `---
name: sheets
description: Use this skill whenever a task involves an Excel workbook (.xlsx, .xlsm) or a CSV or TSV file - finding out what a spreadsheet holds, answering questions from its data, adding or changing rows, values or formulas, inserting or deleting rows, columns or sheets, sorting, copying, moving or find-and-replace, notes and hyperlinks, charts, making a sheet look professional or styling it as asked (number formats, highlights, dropdowns, frozen headers), converting between CSV and Excel, or checking a workbook for errors before handing it over. Use it even when the user only names the file or calls it the report or the budget, and use it instead of writing openpyxl or pandas code. It runs the sheets command-line tool, whose output is sized for the context window. Not for Google Sheets, Apple Numbers or legacy .xls files.
license: MIT
compatibility: Needs the sheets command-line tool on the PATH (go install github.com/eemax/sheets/cmd/sheets@latest). Works on local files. Once a day it reads one small file from github.com to learn of a new version (SHEETS_UPDATE=off stops that).
metadata:
  author: eemax
  repository: https://github.com/eemax/sheets
---

`

// skillBody is the instructions with the guide's topics linked by link
// (each [[topic]] of skill-body.md).
func skillBody(link func(topic string) string) string {
	body := skillBodySource
	for _, t := range docTopics {
		body = strings.ReplaceAll(body, "[["+t.name+"]]", link(t.name))
	}
	return body
}

// skillFiles are the skill's files, by path within its folder.
func skillFiles() map[string]string {
	files := map[string]string{
		"SKILL.md": skillFront + skillBody(func(t string) string {
			return "[references/" + t + ".md](references/" + t + ".md)"
		}),
	}
	sections := docSections()
	for _, t := range docTopics {
		// A section stands alone as a file: its heading at the top.
		files["references/"+t.name+".md"] = "#" + strings.TrimPrefix(sections[t.heading], "##")
	}
	return files
}

// Check the entire install before writing any part. A reference unknown to
// this version could equally be somebody's notes: never clear the folder. sum, where it is
// given, is of the skill there is to be: any other is left (refreshable). A file somebody
// changes after that is not replaced either, since Publish wants the one that was looked at.
func installSkill(root string, files map[string]string, replace, dry bool, sum string) error {
	for _, dir := range []string{root, filepath.Join(root, "references")} {
		if st, err := os.Lstat(dir); err == nil && !st.IsDir() {
			return fmt.Errorf("%s is not a directory or is a link: choose another --dir", dir)
		} else if err != nil && !os.IsNotExist(err) {
			return err
		}
	}
	names := make([]string, 0, len(files))
	for name := range files {
		names = append(names, name)
	}
	slices.SortFunc(names, func(a, b string) int { // SKILL.md, which says the version, last
		return cmp.Or(cmp.Compare(strings.Count(b, "/"), strings.Count(a, "/")), cmp.Compare(a, b))
	})
	was := map[string]os.FileInfo{}
	for _, name := range names {
		path := filepath.Join(root, filepath.FromSlash(name))
		st, err := os.Lstat(path)
		if os.IsNotExist(err) {
			was[name] = nil
			continue
		}
		if err != nil {
			return err
		}
		if !st.Mode().IsRegular() {
			return fmt.Errorf("%s is not a regular file: choose another --dir", path)
		}
		if st.Size() == int64(len(files[name])) {
			if b, err := os.ReadFile(path); err == nil && string(b) == files[name] {
				continue
			}
		}
		if !replace {
			return fmt.Errorf("%s already exists: choose another --dir, or --replace to update the skill files", path)
		}
		was[name] = st
	}
	if sum != "" {
		if err := refreshable(root, sum); err != nil {
			return err
		}
	}
	if dry {
		return nil
	}
	if err := os.MkdirAll(filepath.Join(root, "references"), 0o755); err != nil {
		return err
	}
	// The note there is, of an install that was ended, and then this one's. A file of that name
	// which is no such note is somebody's: it stays, and this install has none. If it is ended
	// its skill passes for edited, and is left for the person to replace.
	half := filepath.Join(root, halfDone)
	st, err := os.Lstat(half)
	note, known := readNote(root)
	if os.IsNotExist(err) {
		st, known = nil, true
	}
	if over, ok := readSkill(root); ok && known && len(was) > 0 {
		text := newNote(over.version, root, names, files)
		if err := claim.Publish(half, st, func(w io.Writer) error {
			_, err := io.WriteString(w, text)
			return err
		}); err != nil {
			return fmt.Errorf("cannot install in %s: %w", root, err)
		}
		note.text = text
	}
	for _, name := range names {
		st, write := was[name]
		if !write {
			continue
		}
		path := filepath.Join(root, filepath.FromSlash(name))
		if err := claim.Publish(path, st, func(w io.Writer) error {
			_, err := io.WriteString(w, files[name])
			return err
		}); err != nil {
			return fmt.Errorf("cannot install %s: %w", path, err)
		}
		installed(name)
	}
	if st, err := os.Lstat(half); err == nil {
		if is, ok := readNote(root); ok && is.text == note.text { // not another install's
			return claim.Remove(half, st)
		}
	}
	return nil
}

// installed is told of each file that is written: a test has an install end there.
var installed = func(name string) {}

func (a *app) skillCmd() *cobra.Command {
	var install, project, agents, replace bool
	var dir, refresh string
	cmd := &cobra.Command{
		Use:   "skill",
		Short: "Print or install the agent skill that teaches agents to use sheets",
		Long: `Print the sheets skill's SKILL.md, or install the skill so agents pick sheets
up by themselves when a task involves a spreadsheet. The skill follows the
Agent Skills format (agentskills.io): a sheets folder with SKILL.md and
references/, one file per topic of the guide.

  sheets skill --install                  # ~/.claude/skills/sheets (Claude Code)
  sheets skill --install --agents         # ~/.agents/skills/sheets (VS Code, Codex and other agents)
  sheets skill --install --project        # ./.claude/skills/sheets, this project only
  sheets skill --install --dir DIR        # DIR/sheets

After updating sheets, install again with --replace to update the skill.`,
		Args: cobra.NoArgs,
		RunE: func(cmd *cobra.Command, args []string) error {
			if !install {
				if replace || refresh != "" {
					return fmt.Errorf("--replace goes with --install")
				}
				if project || agents || dir != "" {
					return fmt.Errorf("--project, --agents and --dir go with --install")
				}
				a.printf("%s", skillFiles()["SKILL.md"])
				fmt.Fprintln(a.stderr, "note: its references/*.md are made by --install; here, sheets agent-docs TOPIC prints them")
				return nil
			}
			if dir == "" {
				client := ".claude"
				if agents {
					client = ".agents"
				}
				base := "."
				if !project {
					home, err := os.UserHomeDir()
					if err != nil {
						return err
					}
					base = home
				}
				dir = filepath.Join(base, client, "skills")
			} else if project || agents {
				return fmt.Errorf("--dir names the skills directory itself; leave out --project and --agents")
			}
			root := filepath.Join(dir, skillName)
			files := marked(skillFiles(), version())
			if err := installSkill(root, files, replace || refresh != "", a.dryRun, refresh); err != nil {
				return err
			}
			refs := len(files) - 1
			if a.dryRun {
				a.printDryRun()
				a.printf("would install %s (SKILL.md and %d references)\n", root, refs)
				return nil
			}
			a.printf("installed %s (SKILL.md and %d references)\n", root, refs)
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&install, "install", false, "write the skill folder instead of printing SKILL.md")
	f.BoolVar(&replace, "replace", false, "with --install, replace differing skill files")
	f.StringVar(&refresh, "refresh", "", "with --install, replace the skill of this checksum, of an older version and not edited (sheets update gives it)")
	f.MarkHidden("refresh")
	f.BoolVar(&agents, "agents", false, "install into .agents/skills, which VS Code, Codex and other agents read, instead of .claude/skills")
	f.BoolVar(&project, "project", false, "install into the current directory instead of your home directory")
	f.StringVar(&dir, "dir", "", "install into this skills directory")
	return cmd
}
