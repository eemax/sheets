//go:build unix

package claim

import (
	"errors"
	"io/fs"
	"os"
	"syscall"
)

// lock takes the lock on f if nobody has it. It goes with f.
func lock(f *os.File) (free bool, err error) {
	for {
		switch err = syscall.Flock(int(f.Fd()), syscall.LOCK_EX|syscall.LOCK_NB); {
		case err == nil:
			return true, nil
		case errors.Is(err, syscall.EWOULDBLOCK):
			return false, nil
		case !errors.Is(err, syscall.EINTR):
			return false, err
		}
	}
}

// drop takes the lock file away while it is locked: who opened it before sees that it is gone.
func drop(f *os.File) {
	os.Remove(f.Name())
	f.Close()
}

// names is how many names a file has.
func names(st fs.FileInfo) int {
	if s, ok := st.Sys().(*syscall.Stat_t); ok && st.Mode().IsRegular() {
		return int(s.Nlink)
	}
	return 1
}
