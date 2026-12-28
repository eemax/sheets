//go:build !darwin && !linux

package claim

import "errors"

func canStage(string) bool { return false }

func swap(_, _ string) error  { return errors.ErrUnsupported }
func place(_, _ string) error { return errors.ErrUnsupported }
