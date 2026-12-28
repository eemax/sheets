package claim

import (
	"errors"
	"os"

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
