package engine

import "sync"

// formats keeps format codes parsed: a workbook has a few, and a column shown
// or a formula filled down asks for the same one for every number. What
// parseFormat gives is only read, so goroutines share it.
var formats = formatCache{byCode: map[string]*format{}}

// maxFormats and maxCode bound it: a formula can make codes up without end
// (TEXT(A1,B1)).
const (
	maxFormats = 1024
	maxCode    = 255 // the longest Excel takes
)

type formatCache struct {
	mu     sync.RWMutex
	byCode map[string]*format
}

// formatOf is parseFormat, once for each code.
func formatOf(code string) *format {
	if len(code) > maxCode {
		return parseFormat(code)
	}
	formats.mu.RLock()
	f := formats.byCode[code]
	formats.mu.RUnlock()
	if f != nil {
		return f
	}
	f = parseFormat(code)
	formats.mu.Lock()
	if len(formats.byCode) >= maxFormats {
		clear(formats.byCode)
	}
	formats.byCode[code] = f
	formats.mu.Unlock()
	return f
}
