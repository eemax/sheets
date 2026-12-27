package claim

import (
	"bytes"
	"os"
	"strings"
	"syscall"
	"unsafe"

	"golang.org/x/text/unicode/norm"
)

// spelled is the path of a file as the disk has it: mostly it takes Book.xlsx and book.xlsx
// for one.
func spelled(path string) string {
	f, err := os.OpenFile(path, os.O_RDONLY|syscall.O_NONBLOCK, 0)
	if err != nil {
		return path
	}
	defer f.Close()
	const getPath = 50 // F_GETPATH
	var b [1024]byte
	if _, _, e := syscall.Syscall(syscall.SYS_FCNTL, f.Fd(), getPath, uintptr(unsafe.Pointer(&b[0]))); e != 0 {
		return path
	}
	got, _, _ := bytes.Cut(b[:], []byte{0})
	// A file with several names gives any of them.
	if own := string(got); strings.EqualFold(norm.NFC.String(own), norm.NFC.String(path)) {
		return own
	}
	return path
}
