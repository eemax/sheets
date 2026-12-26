//go:build !unix && !windows

package claim

import (
	"errors"
	"io/fs"
	"os"
)

func lock(*os.File) (bool, error) { return false, errors.ErrUnsupported }
func drop(f *os.File)             { f.Close(); os.Remove(f.Name()) }
func names(fs.FileInfo) int       { return 1 }
