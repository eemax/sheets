package sheets

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/cli"
)

// withFolders is a workbook's file with an entry for each folder, as some programs
// write them: method is theirs, for deflated ones hold two bytes of nothing.
func withFolders(t *testing.T, data []byte, method uint16) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	met := map[string]bool{}
	for _, zf := range zr.File {
		for i, c := range zf.Name {
			if dir := zf.Name[:i] + "/"; c == '/' && !met[dir] {
				met[dir] = true
				raw := []byte{}
				if method == zip.Deflate {
					raw = []byte{3, 0}
				}
				// A folder's own bytes cannot be written by archive/zip: it is given
				// another name of the same length until the file is there.
				as := strings.TrimSuffix(dir, "/") + "\x01"
				w, err := zw.CreateRaw(&zip.FileHeader{Name: as, Method: method, CompressedSize64: uint64(len(raw))})
				if err == nil {
					_, err = w.Write(raw)
				}
				if err != nil {
					t.Fatal(err)
				}
			}
		}
		r, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		w, err := zw.Create(zf.Name)
		if err == nil {
			_, err = io.Copy(w, r)
		}
		r.Close()
		if err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	b := out.Bytes()
	for dir := range met {
		b = bytes.ReplaceAll(b, []byte(strings.TrimSuffix(dir, "/")+"\x01"), []byte(dir))
	}
	return b
}

// A zip may have entries for its folders ("xl/"): the workbook opens, both editors
// change it, and its file is written with all it held.
func TestFolderEntries(t *testing.T) {
	defer func() { cli.Whole = false }()
	names := []string{"review-names.xlsx", "paint_openpyxl.xlsx", "noresults.xlsx"}
	edits := [][]string{{"set", "A2", "7"}, {"style", "A1:B2", "bold"}, {"rows", "insert", "2"}, {"note", "A1", "hello"}, {"name", "A1", "Folder_Test"},
		{"cond", "A1:A5", "> 3", "fill=red"}, {"chart", "add", "A1:B5"}, {"rename", "Other"}}
	for _, stream := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", stream)
		for _, name := range names {
			plain, err := os.ReadFile("internal/xlsx/testdata/" + name)
			if err != nil {
				t.Fatal(err)
			}
			for _, method := range []uint16{zip.Store, zip.Deflate} {
				folders := withFolders(t, plain, method)
				for _, words := range edits {
					for _, cli.Whole = range []bool{false, true} {
						after := func(data []byte) (string, []byte, error) {
							book, err := Open(name, data)
							if err != nil {
								return "", nil, err
							}
							at := book.Sheets()[0]
							on := append([]string{}, words...)
							switch on[0] {
							case "rows":
								on[2] = "'" + at + "'!" + on[2]
							case "rename":
								on = []string{"sheet", "rename", at, "Other"}
							case "chart":
								on[2] = "'" + at + "'!" + on[2]
							default:
								on[1] = "'" + at + "'!" + on[1]
							}
							c, err := book.Run(Cmd(on...))
							if err != nil {
								return "refused: " + err.Error(), nil, nil
							}
							b, err := c.After.Bytes()
							if err != nil {
								return "", nil, err
							}
							again, err := Open(name, b)
							if err != nil {
								return "", nil, err
							}
							return again.holds(), b, nil
						}
						what := name + " by " + stream + ": " + strings.Join(words, " ")
						want, _, err := after(plain)
						if err != nil {
							t.Fatal(what, err)
						}
						got, b, err := after(folders)
						if err != nil || got != want {
							t.Errorf("%s, with folders by method %d: %v; %.200s, without %.200s", what, method, err, got, want)
						} else if b == nil {
							if words[0] != "chart" {
								t.Errorf("%s: %s", what, got)
							}
						} else if zr, err := zip.NewReader(bytes.NewReader(b), int64(len(b))); err != nil {
							t.Error(what, err)
						} else {
							for _, zf := range zr.File { // each part can be read
								if strings.HasSuffix(zf.Name, "/") {
									t.Error(what, "leaves the entry", zf.Name)
								} else if r, err := zf.Open(); err != nil {
									t.Error(what, zf.Name, err)
								} else if _, err := io.Copy(io.Discard, r); err != nil {
									t.Error(what, zf.Name, err)
								}
							}
						}
					}
				}
			}
		}
	}
}
