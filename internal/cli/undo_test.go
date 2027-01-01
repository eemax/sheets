package cli

import (
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// Use the same book and commands as the out-of-sight tests, with a few
// preparations so each command actually saves. A file in place of the cache
// breaks the journal even for a user who can write a read-only directory.
func TestEveryEditReportsMissingUndo(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	book := sightBook(t, "folded")
	dir := t.TempDir()
	blocked := filepath.Join(dir, "blocked")
	if err := os.WriteFile(blocked, nil, 0600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("SHEETS_CACHE_DIR", blocked)
	extra := map[string]string{
		"chart set":    "chart add B Data!A1:C9 --type bar --at H2; chart set B Data!H2 --title Units",
		"chart delete": "chart add B Data!A1:C9 --type bar --at H2; chart delete B Data!H2",
		"check":        "check B --fix --fail-on never",
		"convert":      "convert B out.csv --replace",
		"name":         "name B Data!C2:C6 Total; name B --rename Total Grand",
		"cols delete":  "cols delete B Deals[Units]",
		"cols unfold":  "cols group B Data!B:C --fold; cols unfold B Data!B:C",
		"sort":         "sort B Data!A6:E9 B:desc",
		"do":           "do B 'cols delete Data!C' 'style Data!A2 bold'",
	}
	for _, c := range Commands() {
		switch c.Name {
		case "agent-docs", "functions", "render", "chart list", "diff", "find", "info", "lint", "peek", "read":
			continue // no workbook save
		}
		t.Run(c.Name, func(t *testing.T) {
			file := filepath.Join(t.TempDir(), "book.xlsx")
			data := book
			if c.Name == "check" {
				f := excelize.NewFile()
				defer f.Close()
				if err := f.SetCellFormula("Sheet1", "A1", "2+3"); err != nil {
					t.Fatal(err)
				}
				buf, err := f.WriteToBuffer()
				if err != nil {
					t.Fatal(err)
				}
				data = buf.Bytes()
			}
			form := extra[c.Name]
			if form == "" {
				form = sightExempt[c.Name][0]
				if forms := sightForms[c.Name]; len(forms) > 0 {
					form = forms[0]
				}
			}
			if form == "" {
				t.Fatal("give a command that saves")
			}
			for _, js := range []bool{false, true} {
				if err := os.WriteFile(file, data, 0600); err != nil {
					t.Fatal(err)
				}
				lines := strings.Split(form, "; ")
				var held []HeldStep
				for i, line := range lines {
					args, err := words.Texts(line)
					if err != nil {
						t.Fatal(err)
					}
					at := slices.Index(args, "B")
					if at < 0 {
						t.Fatal("missing file in " + line)
					}
					step := HeldStep{Args: slices.Concat(args[:at], args[at+1:]), JSON: js}
					if input := sightInput[line]; input != "" {
						step.Input = []byte(input)
					}
					args[at] = file
					if c.Name == "convert" {
						step.Files = map[string][]byte{"out.csv": []byte("old\n")}
						args[at+1] = file + ".csv"
						if err := os.WriteFile(args[at+1], []byte("old\n"), 0600); err != nil {
							t.Fatal(err)
						}
					}
					held = append(held, step)
					if js {
						args = append(args, "--json")
					}
					var out, bad bytes.Buffer
					if code := Main(args, strings.NewReader(sightInput[line]), &out, &bad); code != 0 {
						t.Fatalf("%s: %d: %s%s", line, code, out.String(), bad.String())
					}
					if i != len(lines)-1 {
						continue
					}
					assertNoUndo(t, out.String())
					warning := strings.TrimSpace(bad.String())
					if !strings.HasPrefix(warning, "warning: could not record undo history:") {
						t.Fatalf("%s: %q\n%s", line, warning, out.String())
					}
					if js {
						var result struct {
							Warning string `json:"undo_warning"`
						}
						if err := json.Unmarshal(out.Bytes(), &result); err != nil || "warning: "+result.Warning != warning {
							t.Errorf("stderr %s, JSON %s: %v", warning, out.String(), err)
						}
					}
				}
				start := xlsx.NewState(data)
				r, err := RunHeld("book.xlsx", start, held)
				if err != nil {
					t.Fatal(err)
				}
				if c.Name != "convert" && r.After == start {
					t.Errorf("%s: held run lost a real change", form)
				}
				for _, said := range r.Said {
					assertNoUndo(t, string(said))
					if bytes.Contains(said, []byte("undo_warning")) {
						t.Errorf("a held command tried to journal: %s", said)
					}
				}
			}
			t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
			journalEdit(t, file, data, form, c.Name == "convert")
		})
	}
}

func assertNoUndo(t *testing.T, text string) {
	t.Helper()
	for _, promise := range []string{"sheets undo ", "undo with:", "one undo step", "sheets diff "} {
		if strings.Contains(text, promise) {
			t.Errorf("promised %q: %s", promise, text)
		}
	}
}

func TestUndoNeedsThisSave(t *testing.T) {
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(t.TempDir(), "cache [local]"))
	data := []byte("Item,Stock\nPen,8\nBook,3\n")
	file := filepath.Join(t.TempDir(), "shop list.csv")
	for _, js := range []bool{false, true} {
		t.Setenv("SHEETS_UNDO", "")
		if err := os.WriteFile(file, data, 0600); err != nil {
			t.Fatal(err)
		}
		args := []string{"rows", "delete", file, "2"}
		if js {
			args = append(args, "--json")
		}
		out, code := runCLI("", args...)
		if code != 0 || !strings.Contains(out, "sheets undo "+shellQuote(file)) {
			t.Fatalf("saved: %d %s", code, out)
		}
		out, code = runCLI("", append(args, "--dry-run")...)
		if code != 0 {
			t.Fatal(out)
		}
		assertNoUndo(t, out)
		out, code = runCLI("", "undo", file)
		if got, err := os.ReadFile(file); code != 0 || err != nil || !bytes.Equal(got, data) {
			t.Fatalf("undo: %d %s: %s %v", code, out, got, err)
		}
		for _, command := range [][]string{{"rows", "delete", "2"}, {"do", "rows delete 2"}, {"script", "-e", "workbook.getActiveWorksheet().getRange('B2').setValue(7)"}} {
			r, err := RunHeld("shop.csv", xlsx.NewState(data), []HeldStep{{Args: command, JSON: js}})
			if err != nil {
				t.Fatal(err)
			}
			assertNoUndo(t, string(r.Said[0]))
		}
		t.Setenv("SHEETS_UNDO", "off")
		out, code = runCLI("", args...)
		if code != 0 || !strings.Contains(out, "undo is off") {
			t.Fatalf("off: %d %s", code, out)
		}
		assertNoUndo(t, out)
	}
}

// Losing history must not change the exit status or silently lose the edit.
func TestCSVSaveWithoutUndo(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "")
	file := filepath.Join(t.TempDir(), "items.csv")
	if err := os.WriteFile(file, []byte("Item,Stock\nPen,8\nBook,3\n"), 0600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("SHEETS_CACHE_DIR", file) // not a directory
	var out, bad bytes.Buffer
	if code := Main([]string{"rows", "delete", file, "2", "--json"}, nil, &out, &bad); code != 0 {
		t.Fatalf("exit %d: %s%s", code, out.String(), bad.String())
	}
	assertNoUndo(t, out.String())
	var report struct {
		Warning string `json:"undo_warning"`
		Removed int    `json:"removed_values"`
	}
	if err := json.Unmarshal(out.Bytes(), &report); err != nil || report.Removed != 2 || report.Warning == "" || bad.String() != "warning: "+report.Warning+"\n" {
		t.Fatalf("JSON %s, stderr %s: %v", out.String(), bad.String(), err)
	}
	if got, err := os.ReadFile(file); err != nil || string(got) != "Item,Stock\nBook,3\n" {
		t.Fatalf("saved %q: %v", got, err)
	}
}

// A truncated package and a plausible, same-length CSV are both wrong.
// Neither --force nor a comparison should accept them. The entry must
// still be there if the original copy can be recovered.
func TestUndoChecksTheKeptBytes(t *testing.T) {
	for _, ext := range []string{"xlsx", "csv"} {
		t.Run(ext, func(t *testing.T) {
			cache := t.TempDir()
			t.Setenv("SHEETS_CACHE_DIR", cache)
			t.Setenv("SHEETS_UNDO", "")
			file := filepath.Join(t.TempDir(), "S."+ext)
			journalLine(t, file, "set B S!A1 7", "")
			before := journalFile(t, file)
			journalLine(t, file, "set B S!A1 8", "")
			good := journalFile(t, file)
			copies, err := filepath.Glob(filepath.Join(cache, "undo", "*", "*.xlsx"))
			if err != nil || len(copies) != 1 {
				t.Fatalf("undo copies: %v, %v", copies, err)
			}
			bad := bytes.ReplaceAll(before, []byte("7"), []byte("9"))
			if ext == "xlsx" {
				bad = before[:300]
			}
			if err := os.WriteFile(copies[0], bad, 0600); err != nil {
				t.Fatal(err)
			}
			for _, args := range [][]string{{"undo", file}, {"undo", file, "--force"}, {"undo", file, "--dry-run"}, {"diff", file}} {
				out, code := runCLI("", args...)
				if code == 0 || !strings.Contains(out, "damaged undo copy") || strings.Contains(out, "undid ") {
					t.Errorf("%v: exit %d, %s", args, code, out)
				}
				if !bytes.Equal(journalFile(t, file), good) || journalEntries(t, file) != 2 {
					t.Fatalf("%v changed the file or history", args)
				}
			}
			if err := os.WriteFile(copies[0], before, 0600); err != nil {
				t.Fatal(err)
			}
			journalLine(t, file, "undo B", "")
			if !bytes.Equal(journalFile(t, file), before) {
				t.Fatal("undo did not restore the repaired copy")
			}
		})
	}
}

// The old journal kept even CSV copies as .xlsx and recorded only the
// checksum after each edit. Sequence numbers could be seconds apart.
func TestUndoOldJournal(t *testing.T) {
	cache := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", cache)
	t.Setenv("SHEETS_UNDO", "")
	file := filepath.Join(t.TempDir(), "book.csv")
	const first, second = "Qty,Price\n5,8\n", "Qty,Price\n6,8\n"
	writeText(t, file, second)
	real := claim.Real(file)
	dir := filepath.Join(cache, "undo", fmt.Sprintf("%x", sha256.Sum256([]byte(real)))[:16])
	if err := os.MkdirAll(dir, 0700); err != nil {
		t.Fatal(err)
	}
	old := func(seq, qty int, before, after string) string {
		base := filepath.Join(dir, fmt.Sprintf("%06d", seq))
		writeText(t, base+".json", fmt.Sprintf(`{"seq":%d,"path":%q,"command":"set book.csv A2 %d","time":"2026-12-31T10:11:12Z","after":"%x","existed":true}`,
			seq, real, qty, sha256.Sum256([]byte(after))))
		writeText(t, base+".xlsx", before)
		return base + ".xlsx"
	}
	old(100001, 5, "Qty,Price\n4,8\n", first)
	copyFile := old(100007, 6, first, second)

	// An unrelated edit must save and undo normally beside old records.
	journalLine(t, file, "set B B2 9", "")
	if got := string(journalFile(t, file)); got != "Qty,Price\n6,9\n" {
		t.Fatalf("edit: %q", got)
	}
	if out := journalLine(t, file, "diff B --since 2", ""); !strings.Contains(out, "before set book.csv A2 6") {
		t.Fatal(out)
	}
	journalLine(t, file, "undo B", "")
	if got := string(journalFile(t, file)); got != second {
		t.Fatalf("undo new edit: %q", got)
	}
	out := journalLine(t, file, "undo B --list", "")
	if !strings.Contains(out, "A2 5 (cannot undo: no matching checksum") || strings.Count(out, "cannot undo") != 1 {
		t.Fatal(out)
	}
	var entries []struct{ Unavailable string }
	out = journalLine(t, file, "undo B --list --json", "")
	if err := json.Unmarshal([]byte(out), &entries); err != nil || len(entries) != 2 || entries[0].Unavailable == "" || entries[1].Unavailable != "" {
		t.Fatalf("list: %s, %v", out, err)
	}
	journalLine(t, file, "undo B --dry-run", "")

	// A different but perfectly readable CSV could mean an edit between
	// the old saves. Never substitute the previous change's bytes.
	writeText(t, copyFile, "Qty,Price\n5,7\n")
	if out := journalLine(t, file, "undo B --list", ""); strings.Count(out, "cannot undo") != 2 {
		t.Fatal(out)
	}
	for _, args := range [][]string{{"undo", file, "--force"}, {"diff", file}, {"undo", file, "--dry-run"}} {
		if out, code := runCLI("", args...); code == 0 || !strings.Contains(out, "cannot verify") || string(journalFile(t, file)) != second {
			t.Fatalf("%v: %d %s", args, code, out)
		}
	}
	writeText(t, copyFile, first)
	journalLine(t, file, "undo B", "")
	if got := string(journalFile(t, file)); got != first {
		t.Fatalf("undo old edit: %q", got)
	}
	if out, code := runCLI("", "undo", file, "--force"); code == 0 || !strings.Contains(out, "no previous checksum") || string(journalFile(t, file)) != first {
		t.Fatalf("undo oldest: %d %s", code, out)
	}
}

func TestUndoForceNamesTheOutsideVersion(t *testing.T) {
	for _, js := range []bool{false, true} {
		cache := t.TempDir()
		t.Setenv("SHEETS_CACHE_DIR", cache)
		t.Setenv("SHEETS_UNDO", "")
		file := filepath.Join(t.TempDir(), "S.csv")
		journalLine(t, file, "set B S!A1 7", "")
		before := journalFile(t, file)
		journalLine(t, file, "set B S!A1 8", "")
		other := []byte("edited,elsewhere\r\n9,10\r\n")
		if err := os.WriteFile(file, other, 0600); err != nil {
			t.Fatal(err)
		}
		if out, code := runCLI("", "undo", file); code == 0 || !strings.Contains(out, "--force") || !bytes.Equal(journalFile(t, file), other) {
			t.Fatalf("undo: exit %d, %s", code, out)
		}
		cmd := "undo B --force"
		if js {
			cmd += " --json"
		}
		out := journalLine(t, file, cmd, "")
		if !bytes.Equal(journalFile(t, file), before) || journalEntries(t, file) != 1 {
			t.Fatal("did not take back exactly one change")
		}
		kept, err := filepath.Glob(filepath.Join(cache, "undo", "*", "*.undone.csv"))
		if err != nil || len(kept) != 1 || !bytes.Equal(journalFile(t, kept[0]), other) {
			t.Fatalf("outside version: %v, %v", kept, err)
		}
		if js {
			var result struct {
				Moved string `json:"moved_to"`
			}
			if err := json.Unmarshal([]byte(out), &result); err != nil || result.Moved != kept[0] {
				t.Fatalf("undo: %s, %v", out, err)
			}
		} else if !strings.Contains(out, "edited elsewhere was kept at "+kept[0]) || strings.Contains(out, "did not exist") {
			t.Fatalf("undo: %s", out)
		}
		// An ordinary undo still steps back, without overwriting the rescue.
		journalLine(t, file, "undo B", "")
		if _, err := os.Stat(file); !os.IsNotExist(err) || !bytes.Equal(journalFile(t, kept[0]), other) {
			t.Fatalf("undo of creation: %v", err)
		}
	}
}
