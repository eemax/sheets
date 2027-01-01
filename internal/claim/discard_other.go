//go:build !darwin

package claim

import "os"

func (p *passing) discard(_ os.FileInfo) { p.remove() }
