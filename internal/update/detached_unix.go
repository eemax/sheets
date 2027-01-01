//go:build unix

package update

import "syscall"

// detached has a process go on by itself: what ends the command, or its terminal, does not
// end it, and nothing of the command's waits for it.
func detached() *syscall.SysProcAttr { return &syscall.SysProcAttr{Setsid: true} }
