//go:build !unix && !windows

package update

import "syscall"

func detached() *syscall.SysProcAttr { return nil }
