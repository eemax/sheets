//go:build !unix

package testwork

import "time"

var start = time.Now()

// CPU falls back to elapsed time where getrusage isn't available.
func CPU() time.Duration { return time.Since(start) }
