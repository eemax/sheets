//go:build unix

// Package testwork measures work in a test running alone in its process.
// Deadlines, cancellation and waits for other processes still use wall time.
package testwork

import (
	"syscall"
	"time"
)

// CPU counts user and system time on all threads, including collection.
func CPU() time.Duration {
	var u syscall.Rusage
	if err := syscall.Getrusage(syscall.RUSAGE_SELF, &u); err != nil {
		panic(err)
	}
	return time.Duration(u.Utime.Nano() + u.Stime.Nano())
}
