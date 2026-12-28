package claim

import (
	"os"
	"syscall"
	"unsafe"

	"golang.org/x/sys/unix"
)

// A rename carries the original folder's group and ACL. Only stage a
// file elsewhere when the two folders give new files the same access.
// Any ACL (including one on the temporary folder) means create in place.
func canStage(dir string) bool {
	tmp := os.TempDir()
	a, err := os.Stat(dir)
	if err != nil {
		return false
	}
	b, err := os.Stat(tmp)
	if err != nil {
		return false
	}
	x, y := a.Sys().(*syscall.Stat_t), b.Sys().(*syscall.Stat_t)
	return x.Dev == y.Dev && x.Gid == y.Gid && noACL(dir) && noACL(tmp)
}

// getattrlist returns a length followed by an attrreference_t (relative
// offset, byte count). We need only know that the ACL has zero bytes.
// A truncated reply, an error or an unexpected layout is inconclusive.
func noACL(dir string) bool {
	name, err := unix.BytePtrFromString(dir)
	if err != nil {
		return false
	}
	attrs := unix.Attrlist{Bitmapcount: unix.ATTR_BIT_MAP_COUNT, Commonattr: unix.ATTR_CMN_EXTENDED_SECURITY}
	var reply [3]uint32
	_, _, e := syscall.Syscall6(syscall.SYS_GETATTRLIST,
		uintptr(unsafe.Pointer(name)), uintptr(unsafe.Pointer(&attrs)),
		uintptr(unsafe.Pointer(&reply)), unsafe.Sizeof(reply), 0, 0)
	return e == 0 && reply[0] == uint32(unsafe.Sizeof(reply)) && reply[2] == 0
}
