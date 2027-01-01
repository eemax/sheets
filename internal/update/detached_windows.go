package update

import "syscall"

func writable(string) bool { return true } // who cannot make the mark ends at that

// detached has a process go on by itself, without a console of its own.
func detached() *syscall.SysProcAttr {
	const detachedProcess = 0x8
	return &syscall.SysProcAttr{CreationFlags: detachedProcess | syscall.CREATE_NEW_PROCESS_GROUP}
}
