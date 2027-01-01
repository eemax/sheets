//go:build !unix && !windows

package update

import "syscall"

func writable(string) bool { return true }

func detached() *syscall.SysProcAttr { return nil }
