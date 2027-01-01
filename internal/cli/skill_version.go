package cli

import (
	"crypto/sha256"
	_ "embed"
	"encoding/hex"
	"fmt"
	"io/fs"
	"os"
	"os/exec"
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

// oldSkills has the skills of before they said their version, each by its checksum: that of
// v0.1.0, and those of the commits after it, until the first that is marked. None is added.
//
//go:embed old_skills.txt
var oldSkills string

// unmarked is the version that wrote a skill which does not say it, none where it is not known.
func unmarked(sum string) string {
	for line := range strings.Lines(oldSkills) {
		if of, version, _ := strings.Cut(strings.TrimSpace(line), " "); of == sum {
			return version
		}
	}
	if sum == skillSum(skillFiles()) {
		return version() // copied from the repository
	}
	return ""
}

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
	sum      string         // of what stands there
	pristine bool           // it is as it was written, or as an install that was ended left it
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
		if s, ok := readSkill(filepath.Join(home, client, "skills", skillName)); ok {
			s.agents = client == ".agents"
			out = append(out, s)
		}
	}
	return out
}

func readSkill(root string) (s installedSkill, ok bool) {
	s.root = root
	if st, err := os.Lstat(root); err != nil || !st.IsDir() {
		return s, false // none, or a link to where something else keeps it
	}
	text, err := readSmall(filepath.Join(root, "SKILL.md"))
	if err != nil {
		return s, false
	}
	said := map[string]string{}
	front, rest, _ := strings.Cut(text, "\n---\n")
	front += "\n"
	for _, m := range skillMark.FindAllStringSubmatch(front, -1) {
		said[m[1]] = m[2]
	}
	files := map[string]string{"SKILL.md": skillMark.ReplaceAllString(front, "") + "---\n" + rest}
	for _, m := range skillLinks.FindAllStringSubmatch(text, -1) {
		if files[m[1]], err = readSmall(filepath.Join(root, filepath.FromSlash(m[1]))); err != nil {
			files[m[1]] = "gone"
		}
	}
	s.sum = skillSum(files)
	if said["version"] == "" {
		if v := unmarked(s.sum); v != "" {
			said = map[string]string{"version": v, "sum": s.sum}
		} else if v := halfWay(root); v != "" {
			said = map[string]string{"version": v, "sum": s.sum}
		}
	}
	s.version, _ = update.ParseVersion(said["version"])
	s.pristine = said["sum"] == s.sum || halfWay(root) != ""
	s.current = s.sum == skillSum(skillFiles())
	return s, true
}

// An install over another skill writes the references, and SKILL.md last. Until it is done
// halfDone stands beside them: the version there was, and of each file it writes the checksum
// of what was there and of what comes. So what one that was ended left is told from what a
// person edited.
const halfDone = ".installing"

func fileSum(text string) string {
	h := sha256.Sum256([]byte(text))
	return hex.EncodeToString(h[:8])
}

// nowIn is the checksum of a file of a skill, - for none.
func nowIn(root, name string) string {
	text, err := readSmall(filepath.Join(root, filepath.FromSlash(name)))
	if err != nil {
		return "-"
	}
	return fileSum(text)
}

// halfWay gives the version an install that was ended had begun to replace, "" where there
// is none or a file is neither what was there nor what was to come.
func halfWay(root string) string {
	text, err := readSmall(filepath.Join(root, halfDone))
	if err != nil {
		return ""
	}
	version := ""
	for i, line := range strings.Split(strings.TrimSuffix(text, "\n"), "\n") {
		if i == 0 {
			version = line
			continue
		}
		word := strings.Split(line, " ")
		if len(word) != 3 {
			return ""
		}
		if is := nowIn(root, word[0]); is != word[1] && is != word[2] {
			return ""
		}
	}
	return version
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

// bringSkills has the installed skills follow the program to a version. Only what is known to
// be of an older one, and as that wrote it, is replaced, and by the new program, which looks
// again itself right before it writes (refresh): here it was found before, and a person may
// have edited it meanwhile. Of every other it says why it is left, and what replaces it.
func (out *updatedInfo) bringSkills(c update.Copy, to update.Version) {
	say := func(format string, args ...any) { out.Notes = append(out.Notes, fmt.Sprintf(format, args...)) }
	for _, s := range installedSkills() {
		switch {
		case s.version.String() == "":
			say("the skill in %s does not say of which version it is, and is left as it is; to replace it, with what you may have edited: %s", s.root, s.command(c))
			continue
		case to.Before(s.version):
			say("the skill in %s is of %s, which is newer, and is left as it is", s.root, s.version)
			continue
		case !s.version.Before(to):
			continue
		case !s.pristine:
			say("the skill in %s was edited and is left as it is; to replace it: %s", s.root, s.command(c))
			continue
		}
		by := exec.Command(c.Path, "skill", "--install", "--dir", filepath.Dir(s.root), "--refresh", s.sum)
		by.Env = append(os.Environ(), "SHEETS_UPDATE=off")
		var errs strings.Builder
		by.Stderr = &errs
		if err := by.Run(); err != nil {
			why, _, _ := strings.Cut(strings.TrimPrefix(errs.String(), "error: "), "\n")
			if why == "" || len(why) > 500 {
				why = "the skill in " + s.root + " could not be updated"
			}
			say("%s; to replace it: %s", why, s.command(c))
			continue
		}
		out.Skills = append(out.Skills, s.root)
	}
}

// refreshable says why a skill is not one to replace unasked: sum is what it was when that
// was decided.
func refreshable(root, sum string) error {
	s, ok := readSkill(root)
	mine, _ := update.ParseVersion(version())
	switch {
	case !ok:
		return fmt.Errorf("there is no skill in %s any more", root)
	case s.sum != sum || !s.pristine:
		return fmt.Errorf("the skill in %s was edited meanwhile and is left as it is", root)
	case s.version.String() == "" || !s.version.Before(mine):
		return fmt.Errorf("the skill in %s is not of an older version and is left as it is", root)
	}
	return nil
}
