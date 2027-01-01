//go:build !darwin && !linux

package claim

import (
	"errors"
	"io/fs"
	"os"
)

func canStage(string) bool { return false }

func swap(_, _ string) error  { return errors.ErrUnsupported }
func place(_, _ string) error { return errors.ErrUnsupported }

func keepAttributes(string, fs.FileInfo, *os.File) error { return nil }
func sameAttributes(a, b fs.FileInfo) bool               { return true }
