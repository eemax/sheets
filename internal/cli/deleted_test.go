package cli

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestDeletedWordsAreGone(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "words.xlsx")
			run := func(stdin string, args ...string) {
				t.Helper()
				for i := range args {
					if args[i] == "FILE" {
						args[i] = file
					}
				}
				if out, code := runCLI(stdin, args...); code != 0 {
					t.Fatalf("%s: %s", args, out)
				}
			}
			read := func() []byte {
				b, err := os.ReadFile(file)
				if err != nil {
					t.Fatal(err)
				}
				return b
			}
			inspect := func(gone ...string) {
				t.Helper()
				parts, _ := partsOf(t, read())
				checkOwners(t, parts)
				z, err := zip.OpenReader(file)
				if err != nil {
					t.Fatal(err)
				}
				defer z.Close()
				for _, f := range z.File {
					rc, err := f.Open()
					if err != nil {
						t.Fatal(err)
					}
					b, err := io.ReadAll(rc)
					rc.Close()
					if err != nil {
						t.Fatal(err)
					}
					for _, word := range gone {
						if bytes.Contains(b, []byte(word)) {
							t.Errorf("%s still in %s", word, f.Name)
						}
					}
				}
			}
			run("Name\tAmount\nForgottenValue\t12\nSurvivor\t22\n", "write", "FILE", "OldLedger!A1")
			run("", "set", "FILE", "Keep!A1", "Survivor")
			for _, args := range [][]string{
				{"set", "FILE", "OldLedger!A2", "other"},
				{"replace", "FILE", "ForgottenValue", "other"},
				{"clear", "FILE", "OldLedger!A2", "--all"},
				{"rows", "delete", "FILE", "OldLedger!2"},
				{"write", "FILE", "OldLedger!A1", "--clear"},
				{"script", "FILE", "-e", `workbook.getWorksheet("OldLedger").getRange("A2").setValue("other")`},
			} {
				t.Log(args[0])
				was := read()
				run("abc\tdef\n", args...)
				inspect("ForgottenValue")
				if out, code := runCLI("", "read", file, "Keep!A1"); code != 0 || !strings.Contains(out, "Survivor") {
					t.Fatal(out)
				}
				run("", "undo", "FILE")
				if !bytes.Equal(was, read()) {
					t.Fatal("undo did not restore exact package")
				}
			}
			run("", "note", "FILE", "OldLedger!A2", "ForgottenNote")
			run("", "chart", "add", "FILE", "OldLedger!A1:B3", "--title", "ForgottenTitle")
			run("", "sheet", "delete", "FILE", "OldLedger")
			inspect("ForgottenValue", "ForgottenNote", "ForgottenTitle", "OldLedger")
		})
	}
}

func TestDiscardDeadPivotParts(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, mode := range []string{"never", "always"} {
		t.Setenv("SHEETS_STREAM", mode)
		file := filepath.Join(t.TempDir(), "report.xlsx")
		writeText(t, file, string(pivotBook(t)))
		if out, code := pivotCommand(t, file, "sheet delete B Report"); code != 0 {
			t.Fatal(out)
		}
		parts, _ := partsOf(t, mustRead(t, file))
		for name, b := range parts {
			if strings.Contains(name, "/pivot") || strings.Contains(b, "Breakdown") || strings.Contains(b, "/pivotCache") {
				t.Errorf("pivot remains in %s", name)
			}
		}
	}
}
