//go:build darwin || linux

package claim

import (
	"errors"
	"fmt"
	"io/fs"
	"os"
	"strings"

	"golang.org/x/sys/unix"
)

// Copy from the file we read, onto the open draft, never by a name
// someone else may have taken. New files inherit from their directory.
func keepAttributes(path string, was fs.FileInfo, draft *os.File) error {
	src, err := os.OpenFile(path, os.O_RDONLY|unix.O_NONBLOCK|unix.O_NOFOLLOW, 0)
	if err != nil {
		if errors.Is(err, fs.ErrNotExist) || errors.Is(err, unix.ELOOP) {
			return changed(path)
		}
		return err
	}
	defer src.Close()
	if !same(src, was) {
		return changed(path)
	}
	if err := copyAttributes(int(src.Fd()), int(draft.Fd())); err != nil {
		return fmt.Errorf("cannot keep file attributes: %w", err)
	}
	return nil
}

func copyAttributes(src, dst int) error {
	names, err := readAttribute(func(buf []byte) (int, error) { return unix.Flistxattr(src, buf) })
	if err != nil && !errors.Is(err, unix.ENOTSUP) {
		return err
	}
	for key := range strings.SplitSeq(string(names), "\x00") {
		if key == "" || !keepAttribute(key) {
			continue
		}
		value, err := readAttribute(func(buf []byte) (int, error) { return unix.Fgetxattr(src, key, buf) })
		if err == nil {
			err = unix.Fsetxattr(dst, key, value, 0)
		}
		if err != nil {
			return fmt.Errorf("%q: %w", key, err)
		}
	}
	return copyACL(src, dst)
}

// A resource fork can be arbitrarily large. Refuse rather than exhaust
// memory, truncate an attribute or mistake a concurrent resize for success.
func readAttribute(get func([]byte) (int, error)) ([]byte, error) {
	n, err := get(nil)
	if err != nil || n == 0 {
		return nil, err
	}
	if n < 0 || n > 64<<20 {
		return nil, unix.E2BIG
	}
	buf := make([]byte, n)
	if n, err = get(buf); err != nil {
		return nil, err
	}
	if n != len(buf) {
		return nil, unix.ERANGE
	}
	return buf, nil
}
