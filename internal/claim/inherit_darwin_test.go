package claim

import (
	"errors"
	"io"
	"os"
	"os/exec"
	"os/user"
	"path/filepath"
	"strings"
	"syscall"
	"testing"

	"golang.org/x/sys/unix"
)

// Clear even the ACL of a draft left behind by a failing test.
func aclDir(t *testing.T) string {
	t.Helper()
	dir := t.TempDir()
	t.Cleanup(func() {
		if out, err := exec.Command("/bin/chmod", "-RN", dir).CombinedOutput(); err != nil {
			t.Errorf("clearing ACLs: %v: %s", err, out)
		}
	})
	return dir
}

func testACL(t *testing.T, name, rule string) {
	t.Helper()
	if out, err := exec.Command("/bin/chmod", "+a", rule, name).CombinedOutput(); err != nil {
		t.Fatalf("%v: %s", err, out)
	}
}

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
			dir := aclDir(t)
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
					target = aclDir(t)
					t.Setenv("TMPDIR", target)
				}
				u, err := user.Current()
				if err != nil {
					t.Fatal(err)
				}
				testACL(t, target, "user:"+u.Username+" allow read,write,file_inherit")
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
		dir := aclDir(t)
		name := filepath.Join(dir, "book.csv")
		if err := os.WriteFile(name, []byte("old"), 0600); err != nil {
			t.Fatal(err)
		}
		target, rule := name, "everyone deny execute"
		if inherited {
			target, rule = dir, "everyone allow read,file_inherit,only_inherit"
		}
		testACL(t, target, rule)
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
	dir := aclDir(t)
	name := filepath.Join(dir, "list.csv")
	if err := os.WriteFile(name, []byte("keep"), 0600); err != nil {
		t.Fatal(err)
	}
	testACL(t, name, "everyone deny readextattr")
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

// FAT and exFAT can keep named attributes but reject the ACL request.
// An unrelated edit must save, and must still keep the named attributes.
func TestDiskWithoutACLs(t *testing.T) {
	get, conf := getSecurity, pathconf
	t.Cleanup(func() { getSecurity, pathconf = get, conf })
	for _, tc := range []struct {
		name    string
		reply   syscall.Errno
		enabled int
		want    error
	}{
		{"FAT", unix.EINVAL, 0, nil},
		{"unsupported", unix.ENOTSUP, 0, nil},
		{"ACLs enabled", unix.EINVAL, 1, unix.EINVAL},
		{"malformed reply", 0, 0, unix.EINVAL}, // zero length
		{"permission denied", unix.EACCES, 0, unix.EACCES},
	} {
		t.Run(tc.name, func(t *testing.T) {
			getSecurity = func(int, []byte) syscall.Errno { return tc.reply }
			pathconf = func(int, int) (int, error) { return tc.enabled, nil }
			dir := t.TempDir()
			name := filepath.Join(dir, "list.csv")
			if err := os.WriteFile(name, []byte("a,1\n"), 0600); err != nil {
				t.Fatal(err)
			}
			if err := unix.Setxattr(name, "user.tag", []byte("tag"), 0); err != nil {
				t.Fatal(err)
			}
			err := Save(name, func(b []byte) ([]byte, error) { return append(b, "b,2\n"...), nil }, nil)
			if !errors.Is(err, tc.want) {
				t.Fatalf("save: %v, want %v", err, tc.want)
			}
			want := "a,1\n"
			if tc.want == nil {
				want += "b,2\n"
			}
			if got, err := os.ReadFile(name); err != nil || string(got) != want {
				t.Errorf("got %q, %v; want %q", got, err, want)
			}
			buf := make([]byte, 3)
			if _, err := unix.Getxattr(name, "user.tag", buf); err != nil || string(buf) != "tag" {
				t.Errorf("lost tag: %v", err)
			}
			if left, err := os.ReadDir(dir); err != nil || len(left) != 1 {
				t.Fatalf("left %v, %v", left, err)
			}
		})
	}
}

func TestDraftDenyDelete(t *testing.T) {
	t.Setenv("TMPDIR", t.TempDir())
	for _, step := range []string{"save", "publish", "short write"} {
		t.Run(step, func(t *testing.T) {
			dir := aclDir(t)
			name := filepath.Join(dir, "list.csv")
			if err := os.WriteFile(name, []byte("keep"), 0644); err != nil {
				t.Fatal(err)
			}
			testACL(t, name, "everyone deny delete")
			want := fileACL(t, name)
			wantErr := os.ErrPermission
			if step == "short write" {
				wantErr = io.ErrShortWrite
			}
			var err error
			if step == "save" {
				err = Save(name, func([]byte) ([]byte, error) { return []byte("new"), nil },
					func(_, _ []byte) { t.Error("told of a save") })
			} else {
				err = Publish(name, now(name), func(w io.Writer) error {
					_, err := io.WriteString(w, "new")
					if err == nil && step == "short write" {
						return wantErr
					}
					return err
				})
			}
			if !errors.Is(err, wantErr) {
				t.Fatalf("got %v, want %v", err, wantErr)
			}
			keep(t, name)
			if got := fileACL(t, name); got != want {
				t.Errorf("original ACL changed: %q, want %q", got, want)
			}
			if left, err := os.ReadDir(dir); err != nil || len(left) != 1 {
				t.Fatalf("left %v, %v", left, err)
			}
		})
	}
}

// A swap changes the identity passing.remove may unlink. It must not
// change the identity whose ACL we are prepared to clear.
func TestDiscardOnlyClearsDraftACL(t *testing.T) {
	dir := aclDir(t)
	name := filepath.Join(dir, ".sheets-123.new")
	book := filepath.Join(dir, "list.csv")
	for _, file := range []string{name, book} {
		if err := os.WriteFile(file, []byte("keep"), 0644); err != nil {
			t.Fatal(err)
		}
	}
	testACL(t, name, "everyone deny delete")
	want := fileACL(t, name)
	p := passing{name, now(name)}
	p.discard(now(book))
	keep(t, name)
	if got := fileACL(t, name); got != want {
		t.Fatalf("changed the workbook ACL: %q, want %q", got, want)
	}
}
