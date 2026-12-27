//go:build !unix

package claim

import "io/fs"

// No durable identity here: leave an interrupted save alone.
func fileID(fs.FileInfo) string { return "" }
