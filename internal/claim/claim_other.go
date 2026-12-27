//go:build !unix && !windows

package claim

import (
	"errors"
	"io/fs"
	"os"
)

func lock(*os.File) (bool, error) { return false, errors.ErrUnsupported }
func drop(f *os.File) {
	st, _ := f.Stat()
	f.Close()
	passing{f.Name(), st}.remove()
}

func names(fs.FileInfo) int { return 1 }
