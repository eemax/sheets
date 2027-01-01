package cli

import (
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/update"
)

// An installed skill says in its frontmatter which sheets wrote it, and the checksum of what
// that wrote: so one that is older than the program can be told, and one that somebody
// edited since is not replaced unasked. The skill in the repository says neither.

var skillMark = regexp.MustCompile(`(?m)^  (version|sum): (\S+)\n`)

// firstSkill is the checksum of the skill of v0.1.0, which did not say its version.
const firstSkill = "sha256-e292323448349536"

// marked gives a skill's files with that said, by a version that is known.
func marked(files map[string]string, version string) map[string]string {
	if v, ok := update.ParseVersion(version); !ok || strings.Contains(v.String(), "+") {
		return files // of a checkout with changes of its own: two of them may have one name
	}
	out := map[string]string{}
	for name, text := range files {
		out[name] = text
	}
	front, rest, _ := strings.Cut(out["SKILL.md"][4:], "\n---\n")
	out["SKILL.md"] = "---\n" + front + "\n  version: " + version + "\n  sum: " + skillSum(files) + "\n---\n" + rest
	return out
}

var skillLinks = regexp.MustCompile(`\]\((references/[a-z0-9-]+\.md)\)`)

// skillSum is over SKILL.md, without what marked adds, and the references it links to:
// files of a person's own beside them, or left by an older skill, are not of it.
func skillSum(files map[string]string) string {
	h := sha256.New()
	names := []string{}
	for _, m := range skillLinks.FindAllStringSubmatch(files["SKILL.md"], -1) {
		names = append(names, m[1])
	}
	slices.Sort(names)
	for _, name := range append([]string{"SKILL.md"}, slices.Compact(names)...) {
		fmt.Fprintf(h, "%s %d\n%s", name, len(files[name]), files[name])
	}
	return "sha256-" + hex.EncodeToString(h.Sum(nil))[:16]
}

// An installedSkill is one found where sheets skill --install puts them.
type installedSkill struct {
	root     string
	agents   bool           // in ~/.agents, else in ~/.claude
	version  update.Version // that wrote it; none where it is not known
	pristine bool           // it is as it was written
	current  bool           // it is what this program would write
}

// installedSkills are those of the person. What stands in a project is not: nobody asked for
// it here, and who works there together has one.
func installedSkills() (out []installedSkill) {
	home, err := os.UserHomeDir()
	if err != nil {
		return nil
	}
	for _, client := range []string{".claude", ".agents"} {
		s := installedSkill{root: filepath.Join(home, client, "skills", skillName), agents: client == ".agents"}
		if st, err := os.Lstat(s.root); err != nil || !st.IsDir() {
			continue // none, or a link to where something else keeps it
		}
		text, err := readSmall(filepath.Join(s.root, "SKILL.md"))
		if err != nil {
			continue
		}
		said := map[string]string{}
		front, rest, _ := strings.Cut(text, "\n---\n")
		front += "\n"
		for _, m := range skillMark.FindAllStringSubmatch(front, -1) {
			said[m[1]] = m[2]
		}
		files := map[string]string{"SKILL.md": skillMark.ReplaceAllString(front, "") + "---\n" + rest}
		for _, m := range skillLinks.FindAllStringSubmatch(text, -1) {
			if files[m[1]], err = readSmall(filepath.Join(s.root, filepath.FromSlash(m[1]))); err != nil {
				files[m[1]] = "gone"
			}
		}
		sum := skillSum(files)
		if sum == firstSkill {
			said = map[string]string{"version": "v0.1.0", "sum": sum}
		}
		s.version, _ = update.ParseVersion(said["version"])
		s.pristine = said["sum"] == sum
		s.current = sum == skillSum(skillFiles())
		out = append(out, s)
	}
	return out
}

func readSmall(path string) (string, error) {
	st, err := os.Lstat(path)
	if err != nil {
		return "", err
	}
	if !st.Mode().IsRegular() || st.Size() > 1<<20 {
		return "", fs.ErrInvalid
	}
	b, err := os.ReadFile(path)
	return string(b), err
}

func (s installedSkill) command(c update.Copy) string {
	out := c.Self() + " skill --install --replace"
	if s.agents {
		out += " --agents"
	}
	return out
}

// oldSkill is the line on an installed skill that is older than the program, and the word
// it is known by, "" where there is none or its age is not known.
func oldSkill(c update.Copy) (line, word string) {
	for _, s := range installedSkills() {
		if s.current || s.version.String() == "" || !s.version.Before(c.Version) {
			continue
		}
		edited := ""
		if !s.pristine {
			edited = ", edited since,"
		}
		return fmt.Sprintf("note: the installed skill%s is of sheets %s; this is %s. To replace it: %s", edited, s.version, c.Version, s.command(c)), "skill " + c.Version.String()
	}
	return "", ""
}

// skillsToBring are those an update brings along, or names where they were edited.
func skillsToBring() (out []installedSkill) {
	for _, s := range installedSkills() {
		if s.version.String() != "" {
			out = append(out, s)
		}
	}
	return out
}
