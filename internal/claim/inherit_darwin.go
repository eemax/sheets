package claim

import (
	"bytes"
	"encoding/binary"
	"errors"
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

func keepAttribute(string) bool { return true }

// Darwin keeps an ACL separately from the named extended attributes.
// fgetattrlist returns a length followed by the attribute reference and
// the security block. fsetattrlist takes that same buffer without the length.
func copyACL(src, dst int) error {
	// attrreference_t is two words. The filesec header holds a magic
	// number, two UUIDs, an entry count and flags.
	const ref = 8
	const count = 4 + 2*16
	const header = count + 8
	attrs := unix.Attrlist{Bitmapcount: unix.ATTR_BIT_MAP_COUNT, Commonattr: unix.ATTR_CMN_EXTENDED_SECURITY}
	get := func(fd int) ([]byte, error) {
		buf := make([]byte, 4+ref)
		for {
			_, _, e := syscall.Syscall6(syscall.SYS_FGETATTRLIST,
				uintptr(fd), uintptr(unsafe.Pointer(&attrs)), uintptr(unsafe.Pointer(&buf[0])),
				uintptr(len(buf)), unix.FSOPT_REPORT_FULLSIZE, 0)
			if e != 0 {
				return nil, e
			}
			size := int(binary.NativeEndian.Uint32(buf))
			if size < 4+ref || size > 65536 {
				return nil, unix.EINVAL
			}
			if size > len(buf) {
				buf = make([]byte, size)
				continue
			}
			n := int(binary.NativeEndian.Uint32(buf[8:]))
			if n == 0 && size == 4+ref {
				return nil, nil
			}
			if n < header || size != 4+ref+n || binary.NativeEndian.Uint32(buf[4:]) != ref {
				return nil, unix.EINVAL
			}
			return buf[4:size], nil
		}
	}
	acl, err := get(src)
	if errors.Is(err, unix.ENOTSUP) {
		return nil
	}
	if err != nil {
		return err
	}
	current, err := get(dst)
	if err != nil || bytes.Equal(current, acl) {
		return err
	}
	if acl == nil {
		// An absent ACL is returned as an empty reference. To clear an
		// inherited ACL, pass the filesec header with KAUTH_FILESEC_NOACL.
		acl = current[:ref+header]
		binary.NativeEndian.PutUint32(acl[4:], header)
		binary.NativeEndian.PutUint32(acl[ref+count:], ^uint32(0))
	}
	_, _, e := syscall.Syscall6(syscall.SYS_FSETATTRLIST,
		uintptr(dst), uintptr(unsafe.Pointer(&attrs)), uintptr(unsafe.Pointer(&acl[0])),
		uintptr(len(acl)), 0, 0)
	if e != 0 {
		return e
	}
	return nil
}

func sameAttributes(a, b os.FileInfo) bool {
	return a.Sys().(*syscall.Stat_t).Ctimespec == b.Sys().(*syscall.Stat_t).Ctimespec
}
