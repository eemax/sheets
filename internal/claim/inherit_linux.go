package claim

import (
	"errors"
	"os"
	"strings"
	"syscall"

	"golang.org/x/sys/unix"
)

// Let the destination assign group ownership and permissions itself
// where setgid or default ACLs can affect creation.
func canStage(dir string) bool {
	for _, d := range []string{dir, os.TempDir()} {
		st, err := os.Stat(d)
		if err != nil || st.Mode()&os.ModeSetgid != 0 {
			return false
		}
		if _, err := unix.Getxattr(d, "system.posix_acl_default", nil); !errors.Is(err, unix.ENODATA) {
			return false
		}
	}
	return true
}

// Never copy kernel security state (in particular file capabilities)
// onto new content. The POSIX access ACL is itself an extended attribute.
func keepAttribute(name string) bool { return strings.HasPrefix(name, "user.") }

func copyACL(src, dst int) error {
	const key = "system.posix_acl_access"
	acl, err := readAttribute(func(buf []byte) (int, error) { return unix.Fgetxattr(src, key, buf) })
	switch {
	case err == nil:
		return unix.Fsetxattr(dst, key, acl, 0)
	case errors.Is(err, unix.ENOTSUP):
		return nil
	case errors.Is(err, unix.ENODATA):
		// A default ACL may have arrived with the draft.
		err = unix.Fremovexattr(dst, key)
		if errors.Is(err, unix.ENODATA) {
			return nil
		}
	}
	return err
}

func sameAttributes(a, b os.FileInfo) bool {
	return a.Sys().(*syscall.Stat_t).Ctim == b.Sys().(*syscall.Stat_t).Ctim
}
