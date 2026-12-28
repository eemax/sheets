package claim

import (
	"os"
	"os/exec"
	"os/user"
	"path/filepath"
	"strings"
	"syscall"
	"testing"
)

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
	acl := func(name string) string {
		t.Helper()
		out, err := exec.Command("/bin/ls", "-led", name).CombinedOutput()
		if err != nil {
			t.Fatalf("%v: %s", err, out)
		}
		_, tail, _ := strings.Cut(string(out), "\n")
		return tail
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
			if kind == "acl" && !strings.Contains(acl(control), "inherited") {
				t.Fatal("fixture has no inherited ACL")
			}
			check := func(name string) {
				t.Helper()
				if group(name) != group(control) || acl(name) != acl(control) {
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
