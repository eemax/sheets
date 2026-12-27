//go:build race

package testwork

const detector = true

func Size(full, race int) int {
	if !Whole() {
		return race
	}
	return full
}
