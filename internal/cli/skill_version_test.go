package cli

import (
	"compress/gzip"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/update"
)

// putSkill installs a skill as it was in the repository at v0.1.0, or right before skills said
// their version, and gives its folder.
func putSkill(t *testing.T, client, name string) string {
	t.Helper()
	f, err := os.Open(filepath.Join("testdata/skills", name+".txtar.gz"))
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	z, err := gzip.NewReader(f)
	if err != nil {
		t.Fatal(err)
	}
	data, err := io.ReadAll(z)
	if err != nil {
		t.Fatal(err)
	}
	home, _ := os.UserHomeDir()
	root := filepath.Join(home, client, "skills/sheets")
	var names []string
	files := map[string]string{}
	for line := range strings.Lines(string(data)) {
		if name, ok := strings.CutPrefix(line, "-- "); ok && strings.HasSuffix(name, " --\n") {
			names = append(names, strings.TrimSuffix(name, " --\n"))
			continue
		}
		files[names[len(names)-1]] += line
	}
	for _, name := range names {
		at := filepath.Join(root, name)
		os.MkdirAll(filepath.Dir(at), 0o755)
		if err := os.WriteFile(at, []byte(files[name]), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	return root
}

// asVersion has this be a release, in a home of its own.
func asVersion(t *testing.T, v string) update.Copy {
	home := t.TempDir()
	t.Setenv("HOME", home)
	t.Setenv("USERPROFILE", home)
	was := Version
	Version = v
	t.Cleanup(func() { Version = was })
	is, ok := update.ParseVersion(v)
	if !ok {
		t.Fatal(v)
	}
	return update.Copy{Version: is, Way: update.Released, Path: "/x/sheets", Called: "/x/sheets"}
}

func skillAt(t *testing.T, root string) installedSkill {
	t.Helper()
	s, ok := readSkill(root)
	if !ok {
		t.Fatalf("no skill in %s", root)
	}
	return s
}

func addTo(t *testing.T, path, text string) {
	t.Helper()
	b, err := os.ReadFile(path)
	if err == nil {
		err = os.WriteFile(path, append(b, text...), 0o644)
	}
	if err != nil {
		t.Fatal(err)
	}
}

// The skills people have from before one said its version are known by what they say: told of,
// and replaced. One that somebody edited is not known, and is left.
func TestSkillsOfBefore(t *testing.T) {
	c := asVersion(t, "v0.1.1")
	for _, x := range []struct{ name, version string }{{"v0.1.0", "v0.1.0"}, {"before_mark", "v0.1.1-0.20270101122811-69c3d67dbbe4"}} {
		root := putSkill(t, ".claude", x.name)
		s := skillAt(t, root)
		if s.version.String() != x.version || !s.pristine || s.current {
			t.Errorf("%s: %+v", x.name, s)
		}
		want := "note: the installed skill is of sheets " + x.version + "; this is v0.1.1. To replace it: /x/sheets skill --install --replace"
		if line, _ := oldSkill(c); line != want {
			t.Errorf("%s: %q", x.name, line)
		}
		if err := installSkill(root, marked(skillFiles(), "v0.1.1"), true, false, s.sum); err != nil {
			t.Errorf("%s: %v", x.name, err)
		}
		if s := skillAt(t, root); !s.current || !s.pristine || s.version.String() != "v0.1.1" {
			t.Errorf("%s, after it: %+v", x.name, s)
		}
		if line, _ := oldSkill(c); line != "" {
			t.Errorf("%s, after it: %q", x.name, line)
		}
		os.RemoveAll(root)

		root = putSkill(t, ".claude", x.name)
		addTo(t, filepath.Join(root, "references/charts.md"), "\nMine.\n")
		if s := skillAt(t, root); s.version.String() != "" || s.pristine {
			t.Errorf("%s, edited: %+v", x.name, s)
		}
		out := updatedInfo{}
		out.bringSkills(c, c.Version)
		if len(out.Skills) != 0 || len(out.Notes) != 1 || !strings.Contains(out.Notes[0], "does not say of which version it is, and is left as it is; to replace it, with what you may have edited: /x/sheets skill --install --replace") {
			t.Errorf("%s, edited: %+v", x.name, out)
		}
		os.RemoveAll(root)
	}
	// What was built from a checkout says nothing of a skill either.
	putSkill(t, ".claude", "v0.1.0")
	Version = "v0.1.1-0.20270101151447-1529a731b4b7"
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	for _, name := range []string{"SHEETS_UPDATE", "CI", "TF_BUILD", "JENKINS_URL", "TEAMCITY_VERSION", "CODEBUILD_BUILD_ID"} {
		t.Setenv(name, "")
	}
	t.Setenv("XDG_CONFIG_HOME", t.TempDir())
	var errs strings.Builder
	if afterwards([]string{"info", "b.xlsx"}, 0, &errs); errs.Len() != 0 {
		t.Errorf("a checkout says %q", errs.String())
	}
	Version = "v0.1.1"
	if afterwards([]string{"info", "b.xlsx"}, 0, &errs); !strings.Contains(errs.String(), "is of sheets v0.1.0") {
		t.Errorf("a release says %q", errs.String())
	}
}

// Between when an update looked and when it writes, a person may have edited the skill, or put
// a newer one there: then that stays, to the last file.
func TestRefreshLeavesWhatIsNotItsOwn(t *testing.T) {
	asVersion(t, "v0.1.2")
	files := marked(skillFiles(), "v0.1.2")
	for name, edit := range map[string]func(root string){
		"edited":           func(root string) { addTo(t, filepath.Join(root, "SKILL.md"), "\nMine.\n") },
		"reference edited": func(root string) { addTo(t, filepath.Join(root, "references/charts.md"), "\nMine.\n") },
		"newer": func(root string) {
			if err := installSkill(root, marked(skillFiles(), "v0.1.3"), true, false, ""); err != nil {
				t.Fatal(err)
			}
		},
		"gone": func(root string) { os.RemoveAll(root) },
	} {
		t.Run(name, func(t *testing.T) {
			root := putSkill(t, ".claude", "v0.1.0")
			sum := skillAt(t, root).sum
			edit(root)
			was := allFiles(t, root)
			if err := installSkill(root, files, true, false, sum); err == nil {
				t.Error("it was replaced")
			}
			if is := allFiles(t, root); is != was {
				t.Error("it is not as it was")
			}
			os.RemoveAll(root)
		})
	}
	// Edited while the others are being written.
	root := putSkill(t, ".claude", "v0.1.0")
	sum := skillAt(t, root).sum
	defer func() { installed = func(string) {} }()
	first := true
	installed = func(string) {
		if first {
			first = false
			addTo(t, filepath.Join(root, "SKILL.md"), "\nMine.\n")
		}
	}
	if err := installSkill(root, files, true, false, sum); err == nil {
		t.Error("no word of an edit in the middle")
	}
	if b, _ := os.ReadFile(filepath.Join(root, "SKILL.md")); !strings.HasSuffix(string(b), "\nMine.\n") {
		t.Error("an edit in the middle is lost")
	}
	if s := skillAt(t, root); s.pristine {
		t.Error("with an edit in it, it passes for one of sheets' own")
	}
}

func allFiles(t *testing.T, root string) (out string) {
	filepath.WalkDir(root, func(path string, d os.DirEntry, err error) error {
		if err == nil && !d.IsDir() && !strings.HasSuffix(path, "-lock") {
			b, _ := os.ReadFile(path)
			out += path + "\n" + string(b)
		}
		return nil
	})
	return out
}

// An install that is ended after any of its files is told from an edit, and made whole by the
// next update, also by one that has nothing else to do.
func TestRefreshEndedInBetween(t *testing.T) {
	c := asVersion(t, "v0.1.2")
	files := marked(skillFiles(), "v0.1.2")
	defer func() { installed = func(string) {} }()
	for at := 1; ; at++ {
		root := putSkill(t, ".claude", "v0.1.0")
		s, n, ended := skillAt(t, root), 0, false
		installed = func(string) {
			if n++; n == at {
				ended = true
				panic("ended")
			}
		}
		func() {
			defer func() { recover() }()
			if err := installSkill(root, files, true, false, s.sum); err != nil {
				t.Error(err)
			}
		}()
		installed = func(string) {}
		if !ended {
			if at < 5 {
				t.Errorf("only %d files were written", at-1)
			}
			return
		}
		is := skillAt(t, root)
		if is.version.String() != "v0.1.2" { // SKILL.md, which is the last
			if !is.pristine || is.version.String() != "v0.1.0" {
				t.Fatalf("after %d files: %+v", at, is)
			}
			if line, _ := oldSkill(c); !strings.HasPrefix(line, "note: the installed skill is of sheets v0.1.0;") {
				t.Errorf("after %d files: %q", at, line)
			}
			if err := installSkill(root, files, true, false, is.sum); err != nil {
				t.Errorf("after %d files: %v", at, err)
			}
		}
		if is := skillAt(t, root); !is.current || !is.pristine {
			t.Errorf("after %d files, made whole: %+v", at, is)
		}
		os.RemoveAll(root)
	}
}

// A file of a person's own in the skill's folder stays what it is: one with the name of the
// note of an install, and one where the new skill has a reference that the old one had not.
func TestRefreshKeepsFilesOfAPerson(t *testing.T) {
	c := asVersion(t, "v0.1.2")
	files := marked(skillFiles(), "v0.1.2")
	read := func(at string) string {
		b, _ := os.ReadFile(at)
		return string(b)
	}
	older := func(t *testing.T) string {
		root := filepath.Join(t.TempDir(), "sheets")
		if err := installSkill(root, marked(skillFiles(), "v0.1.1"), false, false, ""); err != nil {
			t.Fatal(err)
		}
		return root
	}
	whole := newNote(c.Version, older(t), []string{"SKILL.md", "references/charts.md"}, files)
	for name, note := range map[string]string{
		"a line": "My local progress\n", "a version": "v0.1.1\n", "empty": "", "its first words": noteHead + "v0.1.1\n",
		"cut short": whole[:len(whole)-3], "changed": strings.Replace(whole, "charts", "chants", 1),
	} {
		t.Run(name, func(t *testing.T) {
			root := older(t)
			at := filepath.Join(root, halfDone)
			if err := os.WriteFile(at, []byte(note), 0o644); err != nil {
				t.Fatal(err)
			}
			// Again with nothing to do, and with everything.
			for _, version := range []string{"v0.1.1", "v0.1.2"} {
				if err := installSkill(root, marked(skillFiles(), version), version == "v0.1.2", false, ""); err != nil || read(at) != note {
					t.Errorf("%s: %v, and the file says %q", version, err, read(at))
				}
			}
			if s := skillAt(t, root); !s.pristine || s.version.String() != "v0.1.2" {
				t.Errorf("%+v", s)
			}
			addTo(t, filepath.Join(root, "SKILL.md"), "\nMine.\n")
			s := skillAt(t, root)
			if s.pristine {
				t.Error("it makes an edited skill pass for one of sheets' own")
			}
			if err := installSkill(root, marked(skillFiles(), "v0.1.3"), true, false, s.sum); err == nil || read(at) != note || !strings.HasSuffix(read(filepath.Join(root, "SKILL.md")), "\nMine.\n") {
				t.Errorf("edited: %v", err)
			}
		})
	}
	// Ended, without a note of its own: what is there passes for edited, and stays.
	t.Run("ended", func(t *testing.T) {
		root := putSkill(t, ".claude", "v0.1.0")
		defer os.RemoveAll(root)
		os.WriteFile(filepath.Join(root, halfDone), []byte("My local progress\n"), 0o644)
		defer func() { installed = func(string) {} }()
		installed = func(string) { panic("ended") }
		func() {
			defer func() { recover() }()
			installSkill(root, files, true, false, skillAt(t, root).sum)
		}()
		if s := skillAt(t, root); s.pristine {
			t.Errorf("%+v", s)
		}
	})
	// Another install's note is not this one's to take away.
	t.Run("another's note", func(t *testing.T) {
		root := older(t)
		at := filepath.Join(root, halfDone)
		defer func() { installed = func(string) {} }()
		installed = func(string) { os.WriteFile(at, []byte(whole), 0o644) }
		if err := installSkill(root, files, true, false, ""); err != nil || read(at) != whole {
			t.Errorf("%v, and the note says %q", err, read(at))
		}
	})
	for _, name := range []string{"v0.1.0", "ended"} {
		t.Run("a reference, "+name, func(t *testing.T) {
			root := putSkill(t, ".claude", "v0.1.0")
			defer os.RemoveAll(root)
			mine := filepath.Join(root, "references/filter.md")
			if _, err := os.Lstat(mine); err == nil {
				t.Fatal("v0.1.0 had one")
			}
			if name == "ended" { // by a version that knew of no such reference
				less := marked(skillFiles(), "v0.1.1")
				delete(less, "references/filter.md")
				func() {
					defer func() { recover(); installed = func(string) {} }()
					installed = func(string) { panic("ended") }
					installSkill(root, less, true, false, skillAt(t, root).sum)
				}()
			}
			if err := os.WriteFile(mine, []byte("My filter notes\n"), 0o644); err != nil {
				t.Fatal(err)
			}
			s := skillAt(t, root)
			if !s.pristine || s.version.String() != "v0.1.0" {
				t.Fatalf("%+v", s)
			}
			was := allFiles(t, root)
			err := installSkill(root, files, true, false, s.sum)
			if err == nil || !strings.Contains(err.Error(), "is left as it is, since references/filter.md there is not of it") {
				t.Error(err)
			}
			if allFiles(t, root) != was {
				t.Error("it is not as it was")
			}
			if line, _ := oldSkill(c); !strings.HasPrefix(line, "note: the installed skill, edited since, is of sheets v0.1.0;") {
				t.Errorf("%q", line)
			}
			// What is there already as it is to be is in nobody's way.
			os.WriteFile(mine, []byte(files["references/filter.md"]), 0o644)
			if err := installSkill(root, files, true, false, s.sum); err != nil {
				t.Error(err)
			}
		})
	}
}
