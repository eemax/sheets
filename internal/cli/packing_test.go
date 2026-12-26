package cli

import (
	"archive/zip"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// badlyPacked are the parts that do not say which version of zip unpacks them: Excel opens no file with a part that
// says less than 1.0.
func badlyPacked(t *testing.T, path string) (parts []string) {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, f := range zr.File {
		if f.ReaderVersion < 10 {
			parts = append(parts, f.Name)
		}
	}
	return parts
}

// TestPartsSayHowTheyArePacked: after every kind of change, by each way a file is put
// together. A file that lacks it (earlier builds wrote such) is told of, and made good by
// any change.
func TestPartsSayHowTheyArePacked(t *testing.T) {
	dir := t.TempDir()
	at := filepath.Join(dir, "book.xlsx")
	step := func(args ...string) {
		t.Helper()
		if out, code := runCLI("Rep,Units\nAda,3\nBob,5\nCy,4\n", args...); code != 0 {
			t.Fatalf("%q: exit %d: %s", args, code, out)
		}
		if bad := badlyPacked(t, at); len(bad) > 0 {
			t.Errorf("%q leaves %s without a version", args, strings.Join(bad, ", "))
		}
	}
	step("write", at, "Data!A1")
	for _, whole := range []bool{false, true} {
		Whole = whole
		for _, line := range []string{"chart~add~Data~--type~bar~--title~Units~--at~Data!H2", "set~Data!B2~7", "set~Data!C2:C4~=B{r}*2", "style~Data!A2~bold", "note~Data!A3~look",
			"fmt", "sort~Data~Units:desc", "rows~insert~Data!3", "rows~delete~Data!3", "sheet~add~More", "sheet~rename~More~Words", "sheet~delete~Words", "view~Data~--zoom~90",
			"chart~delete~Data!H2", "cond~Data!B2:B4~> 3~bold", "name~Data!$B$2~Top"} {
			args := strings.Split(line, "~")
			n := 1
			if len(args) > 1 && strings.Contains(" chart rows sheet ", " "+args[0]+" ") {
				n = 2
			}
			step(append(append(append([]string{}, args[:n]...), at), args[n:]...)...)
		}
		step("do", at, "set Data!B3 8", "fmt", "set Data!B3 9")
		step("undo", at)
	}
	Whole = false

	zr, err := zip.OpenReader(at)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	bare := filepath.Join(dir, "bare.xlsx")
	f, err := os.Create(bare)
	if err != nil {
		t.Fatal(err)
	}
	zw := zip.NewWriter(f)
	for _, part := range zr.File {
		fh := part.FileHeader
		fh.ReaderVersion = 0
		r, err := part.OpenRaw()
		if err != nil {
			t.Fatal(err)
		}
		w, err := zw.CreateRaw(&fh)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.Copy(w, r); err != nil {
			t.Fatal(err)
		}
	}
	if zw.Close() != nil || f.Close() != nil {
		t.Fatal("not written")
	}
	given := mustRead(t, bare)
	if out, code := runCLI("", "check", bare); code == 0 || !strings.Contains(out, "will not open this file") {
		t.Errorf("check: exit %d: %s", code, out)
	}
	for _, args := range [][]string{{"set", bare, "Data!B2", "11"}, {"check", bare, "--fix"}, {"style", bare, "Data!A2", "italic"}} {
		if err := os.WriteFile(bare, given, 0o600); err != nil {
			t.Fatal(err)
		}
		if out, code := runCLI("", args...); code != 0 || !strings.Contains(out, "would not open") {
			t.Errorf("%q: exit %d: %s", args[0], code, out)
		}
		if bad := badlyPacked(t, bare); len(bad) > 0 {
			t.Errorf("%q leaves %v", args[0], bad)
		}
	}
}
