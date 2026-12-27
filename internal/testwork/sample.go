package testwork

import (
	"os"
	"path/filepath"
	"slices"
	"strconv"
)

// Only the full check asks the race detector for a slice of a sweep.
// Direct detector runs keep their existing strides. Plain and the
// complete race check take every position in each rotating sweep.
const cycle = 16

var seed = func() int {
	s := os.Getenv("SHEETS_RACE_SEED")
	if !detector || s == "" {
		return -1
	}
	n, err := strconv.Atoi(s)
	if err != nil || n < 0 {
		panic("SHEETS_RACE_SEED must be a nonnegative integer")
	}
	return n
}()

func Sampling() bool { return seed >= 0 }

// Take indexes a stable list before any filtering, so a fixture keeps its
// original random draws. Even short lists contribute on every run.
func Take(i, count int) bool { return take(seed, i, count) }

func take(s, i, count int) bool {
	return s < 0 || i%cycle == s%cycle%min(count, cycle)
}

// Sweep preserves direct go test -race's fixed selection when the check
// runner has requested neither rotation nor the complete detector suite.
func Sweep(i, count int, direct, pinned bool) bool {
	if Sampling() {
		return pinned || Take(i, count)
	}
	return !detector || Whole() || direct
}

// Book selects from the original file list, including the named fixtures
// on every turn of the rotation.
func Book(i int, files []string, stride int, always ...string) bool {
	return Sweep(i, len(files), i%stride == 0, slices.Contains(always, filepath.Base(files[i])))
}

// Cover adds a short example of every command to a rotating slice. A
// command's only example stays in even if a new script changes the order.
func Cover(commands [][]string) []bool { return cover(seed, commands) }

func cover(s int, commands [][]string) []bool {
	keep := make([]bool, len(commands))
	best := map[string]int{}
	for i, list := range commands {
		keep[i] = take(s, i, len(commands))
		for _, name := range list {
			if j, ok := best[name]; !ok || len(list) < len(commands[j]) {
				best[name] = i
			}
		}
	}
	for _, i := range best {
		keep[i] = true
	}
	return keep
}

// Command includes the subcommand for families that put it before the
// workbook name. Keep both editors of a script or scenario together.
func Command(words []string) string {
	if len(words) > 1 {
		switch words[0] {
		case "rows", "cols", "chart", "sheet", "table":
			return words[0] + " " + words[1]
		}
	}
	return words[0]
}

// Whole also includes fixtures that direct go test -race has historically
// selected by a fixed stride. Only scripts/check.sh race requests this.
func Whole() bool { return detector && os.Getenv("SHEETS_WHOLE_RACE") == "1" }
