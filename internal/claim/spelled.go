//go:build !darwin

package claim

// spelled is the path of a file as the disk has it.
func spelled(path string) string { return path }
