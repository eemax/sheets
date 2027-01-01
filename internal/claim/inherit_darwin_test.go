package claim

import (
	"os"
	"os/exec"
	"os/user"
	"path/filepath"
	"strings"
	"syscall"
	"testing"

	"golang.org/x/sys/unix"
)

func fileACL(t *testing.T, name string) string {
	t.Helper()
	out, err := exec.Command("/bin/ls", "-led", name).CombinedOutput()
	if err != nil {
		t.Fatalf("%v: %s", err, out)
	}
	_, tail, _ := strings.Cut(string(out), "\n")
	return tail
}

// Compare both published files to one created in the folder itself.
// A rename from TMPDIR alone would inherit neither its group nor its ACL.
func TestFolderAccess(t *testing.T) {
	tmp := t.TempDir()
	t.Setenv("TMPDIR", tmp)
	group := func(name string) int {
		t.Helper()
		st, err := os.Stat(name)
		if err != nil {
			t.Fatal(err)
		}
		return int(st.Sys().(*syscall.Stat_t).Gid)
	}
	for _, kind := range []string{"group", "acl", "temp-acl"} {
		t.Run(kind, func(t *testing.T) {
			dir := t.TempDir()
			switch kind {
			case "group":
				groups, err := os.Getgroups()
				if err != nil {
					t.Fatal(err)
				}
				for _, g := range groups {
					if g != group(tmp) && os.Chown(dir, -1, g) == nil {
						break
					}
				}
				if group(tmp) == group(dir) {
					t.Skip("no second group available")
				}
			default:
				target := dir
				if kind == "temp-acl" {
					target = t.TempDir()
					t.Setenv("TMPDIR", target)
				}
				u, err := user.Current()
				if err != nil {
					t.Fatal(err)
				}
				if out, err := exec.Command("/bin/chmod", "+a", "user:"+u.Username+" allow read,write,file_inherit", target).CombinedOutput(); err != nil {
					t.Fatalf("%v: %s", err, out)
				}
			}
			control := filepath.Join(dir, "direct")
			if err := os.WriteFile(control, nil, 0644); err != nil {
				t.Fatal(err)
			}
			if kind == "acl" && !strings.Contains(fileACL(t, control), "inherited") {
				t.Fatal("fixture has no inherited ACL")
			}
			check := func(name string) {
				t.Helper()
				if group(name) != group(control) || fileACL(t, name) != fileACL(t, control) {
					t.Fatalf("wrong inherited access on %s", name)
				}
			}
			book := filepath.Join(dir, "book.xlsx")
			for i := range 2 {
				c, err := Take(book, 0)
				if err != nil {
					t.Fatal(err)
				}
				defer c.Release()
				check(c.lock.Name())
				if err := Save(book, func(before []byte) ([]byte, error) { return append(before, 'x'), nil }, nil); err != nil {
					t.Fatal(err)
				}
				c.Release()
				check(book)
				if i == 0 {
					if err := os.Chmod(book, 0660); err != nil {
						t.Fatal(err)
					}
				} else if st, err := os.Stat(book); err != nil || st.Mode().Perm() != 0660 {
					t.Fatal("lost mode on replacement")
				}
			}
		})
	}
}

// A replacement takes the file's ACL, not the directory default. That
// includes a file with no ACL moved into a directory with an ACL.
func TestFileAccess(t *testing.T) {
	t.Setenv("TMPDIR", t.TempDir())
	for _, inherited := range []bool{false, true} {
		dir := t.TempDir()
		name := filepath.Join(dir, "book.csv")
		if err := os.WriteFile(name, []byte("old"), 0600); err != nil {
			t.Fatal(err)
		}
		target, rule := name, "everyone deny execute"
		if inherited {
			target, rule = dir, "everyone allow read,file_inherit,only_inherit"
		}
		if out, err := exec.Command("/bin/chmod", "+a", rule, target).CombinedOutput(); err != nil {
			t.Fatalf("%v: %s", err, out)
		}
		want := fileACL(t, name)
		c, err := Take(name, 0)
		if err != nil {
			t.Fatal(err)
		}
		err = Save(name, func([]byte) ([]byte, error) { return []byte("new"), nil }, nil)
		c.Release()
		if err != nil {
			t.Fatal(err)
		}
		if got := fileACL(t, name); got != want {
			t.Errorf("got ACL %q; want %q", got, want)
		}
	}
}

func TestCannotReadAttributes(t *testing.T) {
	dir := t.TempDir()
	name := filepath.Join(dir, "list.csv")
	if err := os.WriteFile(name, []byte("keep"), 0600); err != nil {
		t.Fatal(err)
	}
	if out, err := exec.Command("/bin/chmod", "+a", "everyone deny readextattr", name).CombinedOutput(); err != nil {
		t.Fatalf("%v: %s", err, out)
	}
	if _, err := unix.Listxattr(name, nil); err == nil {
		t.Skip("can read the attributes despite the ACL")
	}
	c, err := Take(name, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer c.Release()
	err = Save(name, func([]byte) ([]byte, error) { return []byte("new"), nil },
		func(_, _ []byte) { t.Error("told of a save") })
	if err == nil || !strings.Contains(err.Error(), "attributes") || c.Saved() {
		t.Fatalf("did not refuse on unreadable attributes: %v", err)
	}
	c.Release()
	keep(t, name)
	if left, _ := os.ReadDir(dir); len(left) != 1 {
		t.Fatalf("left %v", left)
	}
}
