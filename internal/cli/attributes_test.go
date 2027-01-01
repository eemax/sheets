//go:build darwin || linux

package cli

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"golang.org/x/sys/unix"
)

func TestFileAttributesSurviveEditAndUndo(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	attrs := map[string][]byte{
		"user.sheets.empty":  {},
		"user.sheets.binary": {0, 1, 0xff, 0},
	}
	if runtime.GOOS == "darwin" {
		attrs["com.apple.metadata:_kMDItemUserTags"] = []byte("<plist version=\"1.0\"><array><string>Check\n6</string></array></plist>")
		attrs["com.apple.quarantine"] = []byte("0081;67000000;Test;")
	}
	for _, ext := range []string{".xlsx", ".csv"} {
		t.Run(ext, func(t *testing.T) {
			file := filepath.Join(t.TempDir(), "book"+ext)
			run := func(args ...string) {
				t.Helper()
				if out, code := runCLI("", args...); code != 0 {
					t.Fatalf("%v: %s", args, out)
				}
			}
			if ext == ".csv" {
				if err := os.WriteFile(file, []byte("1\n"), 0600); err != nil {
					t.Fatal(err)
				}
			} else {
				run("set", file, "A1", "1")
			}
			before := mustRead(t, file)
			for key, value := range attrs {
				if err := unix.Setxattr(file, key, value, 0); errors.Is(err, unix.ENOTSUP) {
					t.Skip(err)
				} else if err != nil {
					t.Fatalf("set %s: %v", key, err)
				}
			}
			check := func() {
				t.Helper()
				for key, want := range attrs {
					got := make([]byte, len(want)+1)
					n, err := unix.Getxattr(file, key, got)
					if err != nil || !bytes.Equal(got[:n], want) {
						t.Errorf("lost or changed %s: %v", key, err)
					}
				}
			}
			check()
			run("set", file, "A1", "2")
			if bytes.Equal(before, mustRead(t, file)) {
				t.Fatal("no edit")
			}
			check()
			run("undo", file)
			if !bytes.Equal(before, mustRead(t, file)) {
				t.Fatal("did not restore original file")
			}
			check()
		})
	}
}
