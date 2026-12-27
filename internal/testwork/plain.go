//go:build !race

package testwork

const detector = false

// Size is for repetitions of the same work. Only reduce it for -race,
// and only where both sizes exercise the same paths.
func Size(full, race int) int { return full }
