package claim

import "golang.org/x/sys/unix"

// swap has two files take each other's name, at once.
func swap(a, b string) error { return unix.RenamexNp(a, b, unix.RENAME_SWAP) }

// place gives a file a name nobody has.
func place(a, b string) error { return unix.RenamexNp(a, b, unix.RENAME_EXCL) }
