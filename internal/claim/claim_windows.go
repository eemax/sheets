package claim

import (
	"errors"
	"io/fs"
	"os"
	"syscall"
	"unsafe"
)

var lockFileEx = syscall.NewLazyDLL("kernel32.dll").NewProc("LockFileEx")

func lock(f *os.File) (free bool, err error) {
	const atOnce, alone, taken = 1, 2, syscall.Errno(33)
	var at syscall.Overlapped
	ok, _, err := lockFileEx.Call(f.Fd(), atOnce|alone, 0, 1, 0, uintptr(unsafe.Pointer(&at)))
	if ok != 0 {
		return true, nil
	}
	if errors.Is(err, taken) {
		return false, nil
	}
	return false, err
}

// drop closes the lock file first: Windows removes none that is open, by this or another.
func drop(f *os.File) {
	st, _ := f.Stat()
	f.Close()
	passing{f.Name(), st}.remove()
}

func names(fs.FileInfo) int { return 1 }
