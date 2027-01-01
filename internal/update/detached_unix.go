//go:build unix

package update

import "syscall"

// writable tells whether this process may make files in a folder.
func writable(dir string) bool { return syscall.Access(dir, 2) == nil }

// detached has a process go on by itself: what ends the command, or its terminal, does not
// end it, and nothing of the command's waits for it.
func detached() *syscall.SysProcAttr { return &syscall.SysProcAttr{Setsid: true} }
