//go:build !darwin && !linux

package claim

import "errors"

func swap(_, _ string) error  { return errors.ErrUnsupported }
func place(_, _ string) error { return errors.ErrUnsupported }
