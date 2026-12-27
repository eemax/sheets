//go:build race

package testwork

func Size(full, race int) int { return race }
