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
// Tests can stand in for a volume without extended security.
var pathconf = unix.Fpathconf
var getSecurity = func(fd int, buf []byte) syscall.Errno {
	attrs := unix.Attrlist{Bitmapcount: unix.ATTR_BIT_MAP_COUNT, Commonattr: unix.ATTR_CMN_EXTENDED_SECURITY}
	_, _, e := syscall.Syscall6(syscall.SYS_FGETATTRLIST,
		uintptr(fd), uintptr(unsafe.Pointer(&attrs)), uintptr(unsafe.Pointer(&buf[0])),
		uintptr(len(buf)), unix.FSOPT_REPORT_FULLSIZE, 0)
	return e
}

// attrreference_t is two words. The filesec header holds a magic
// number, two UUIDs, an entry count and flags.
const (
	aclRef    = 8
	aclCount  = 4 + 2*16
	aclHeader = aclCount + 8
)

// fgetattrlist returns a length followed by the attribute reference and
// the security block. fsetattrlist takes that same buffer without the length.
func getACL(fd int) ([]byte, error) {
	buf := make([]byte, 4+aclRef)
	for {
		if e := getSecurity(fd, buf); e != 0 {
			// FAT and exFAT reject the attribute with EINVAL. Check the
			// volume, and never excuse a malformed reply below.
			if e == unix.EINVAL {
				const pcExtendedSecurity = 13 // _PC_EXTENDED_SECURITY_NP
				if enabled, err := pathconf(fd, pcExtendedSecurity); err == nil && enabled == 0 {
					return nil, unix.ENOTSUP
				}
			}
			return nil, e
		}
		size := int(binary.NativeEndian.Uint32(buf))
		if size < 4+aclRef || size > 65536 {
			return nil, unix.EINVAL
		}
		if size > len(buf) {
			buf = make([]byte, size)
			continue
		}
		n := int(binary.NativeEndian.Uint32(buf[8:]))
		if n == 0 && size == 4+aclRef {
			return nil, nil
		}
		if n < aclHeader || size != 4+aclRef+n || binary.NativeEndian.Uint32(buf[4:]) != aclRef {
			return nil, unix.EINVAL
		}
		return buf[4:size], nil
	}
}

func copyACL(src, dst int) error {
	acl, err := getACL(src)
	if errors.Is(err, unix.ENOTSUP) {
		return nil
	}
	if err != nil {
		return err
	}
	return setACL(dst, acl)
}

func setACL(dst int, acl []byte) error {
	current, err := getACL(dst)
	if err != nil || bytes.Equal(current, acl) {
		return err
	}
	if acl == nil {
		// An absent ACL is returned as an empty reference. To clear an
		// inherited ACL, pass the filesec header with KAUTH_FILESEC_NOACL.
		acl = current[:aclRef+aclHeader]
		binary.NativeEndian.PutUint32(acl[4:], aclHeader)
		binary.NativeEndian.PutUint32(acl[aclRef+aclCount:], ^uint32(0))
	}
	attrs := unix.Attrlist{Bitmapcount: unix.ATTR_BIT_MAP_COUNT, Commonattr: unix.ATTR_CMN_EXTENDED_SECURITY}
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

// A copied deny-delete rule can prevent even cleanup after a failed
// rename. Only clear it on the draft, never on the workbook that may
// have traded places with it. Keep the contents private while doing so.
func (p *passing) discard(draft os.FileInfo) {
	if err := p.remove(); !errors.Is(err, os.ErrPermission) || !os.SameFile(p.own, draft) {
		return
	}
	f, err := os.OpenFile(p.name, os.O_RDONLY|unix.O_NONBLOCK|unix.O_NOFOLLOW, 0)
	if err != nil {
		return
	}
	defer f.Close()
	st, err := f.Stat()
	if err != nil || !os.SameFile(st, draft) || names(st) != 1 {
		return
	}
	if f.Chmod(0600) == nil && setACL(int(f.Fd()), nil) == nil {
		p.remove()
	}
}
