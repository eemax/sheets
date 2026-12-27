package main

import (
	"archive/zip"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/xlsxtest"
	"github.com/rogpeppe/go-internal/testscript"
)

// ownCache runs the tests with a cache of their own, those that set none too.
type ownCache struct{ *testing.M }

func (m ownCache) Run() int {
	// Commands join their work before exit. Keep race reporting (exit 66),
	// without a one-second sleep per child, including those outside scripts.
	os.Setenv("GORACE", strings.TrimSpace(os.Getenv("GORACE")+" atexit_sleep_ms=0"))
	return xlsxtest.OwnCache(m.M.Run)
}

func TestMain(m *testing.M) {
	testscript.Main(ownCache{m}, map[string]func(){"sheets": heldMain})
}

// TestScripts runs the end-to-end scripts in testdata/*.txtar. Run with
// -update to rewrite expected output after an intended change.
func TestScripts(t *testing.T) { runScripts(t, "testdata", os.Getenv("SHEETS_STREAM")) }

// TestScriptsBothEditors runs those in testdata/both through the streaming
// editor and through the full one: the same output, for what both work out.
func TestScriptsBothEditors(t *testing.T) {
	for editor, stream := range map[string]string{"stream": "always", "full": "never"} {
		t.Run(editor, func(t *testing.T) { runScripts(t, filepath.Join("testdata", "both"), stream) })
	}
}

func runScripts(t *testing.T, dir, stream string, vars ...string) {
	var files []string
	// Held scripts exercise shared versions. Always run those in full.
	if testwork.Sampling() && len(vars) == 0 {
		entries, err := os.ReadDir(dir)
		if err != nil {
			t.Fatal(err)
		}
		var commands [][]string
		for _, entry := range entries {
			if ext := filepath.Ext(entry.Name()); ext != ".txt" && ext != ".txtar" {
				continue
			}
			file := filepath.Join(dir, entry.Name())
			data, err := os.ReadFile(file)
			if err != nil {
				t.Fatal(err)
			}
			var list []string
			for line := range strings.SplitSeq(string(data), "\n") {
				if strings.HasPrefix(line, "-- ") {
					break
				}
				words := strings.Fields(line)
				for i := 0; i+2 < len(words); i++ {
					if words[i] == "exec" && words[i+1] == "sheets" {
						list = append(list, testwork.Command(words[i+2:]))
						break
					}
				}
			}
			files = append(files, file)
			commands = append(commands, list)
		}
		var selected []string
		for i, keep := range testwork.Cover(commands) {
			if keep {
				selected = append(selected, files[i])
			}
		}
		if len(selected) == 0 {
			t.Fatalf("no scripts in %s", dir)
		}
		files, dir = selected, ""
	}
	testscript.Run(t, testscript.Params{
		Dir:           dir,
		Files:         files,
		UpdateScripts: *update,
		Setup: func(env *testscript.Env) error {
			env.Setenv("SHEETS_CACHE_DIR", env.WorkDir+"/.cache")
			env.Vars = append(env.Vars, vars...)
			// SHEETS_STREAM=always runs every script through the streaming
			// editor, as large files are edited.
			if stream != "" {
				env.Setenv("SHEETS_STREAM", stream)
			}
			env.Setenv("GORACE", os.Getenv("GORACE"))
			return nil
		},
		Cmds: map[string]func(ts *testscript.TestScript, neg bool, args []string){
			// fixture copies workbooks from internal/xlsx/testdata into the
			// work directory.
			"fixture": func(ts *testscript.TestScript, neg bool, args []string) {
				for _, name := range args {
					data, err := os.ReadFile(filepath.Join("..", "..", "internal", "xlsx", "testdata", name))
					ts.Check(err)
					ts.Check(os.WriteFile(ts.MkAbs(filepath.Base(name)), data, 0o644))
				}
			},
			// xmlorder checks that the workbooks' sheets list rows and
			// cells in order, each once, as Excel requires.
			"xmlorder": func(ts *testscript.TestScript, neg bool, args []string) {
				for _, name := range args {
					err := xlsxtest.CheckOrderFile(ts.MkAbs(name))
					if neg && err == nil {
						ts.Fatalf("%s: rows and cells in order", name)
					}
					if !neg && err != nil {
						ts.Fatalf("%s: %v", name, err)
					}
				}
			},
			// shortform checks the last command's change report: one, and
			// under the given number of lines (the head line and what
			// follows it, up to the next-step hints).
			// shortform 15
			"shortform": func(ts *testscript.TestScript, neg bool, args []string) {
				if len(args) != 1 {
					ts.Fatalf("usage: shortform maxlines")
				}
				limit, err := strconv.Atoi(args[0])
				ts.Check(err)
				lines := strings.Split(strings.TrimRight(ts.ReadFile("stdout"), "\n"), "\n")
				start, n := -1, 0
				for i, l := range lines {
					if strings.HasPrefix(l, "change: ") {
						if start >= 0 {
							ts.Fatalf("two change reports: lines %d and %d", start+1, i+1)
						}
						start = i
					}
				}
				if start < 0 {
					if !neg {
						ts.Fatalf("no change report")
					}
					return
				}
				for _, l := range lines[start:] {
					if strings.HasPrefix(l, "next: ") {
						break
					}
					n++
				}
				if neg {
					ts.Fatalf("a change report of %d lines", n)
				}
				if n >= limit {
					ts.Fatalf("the change report has %d lines, %d or more", n, limit)
				}
			},
			// finish runs the commands of the last output's "to finish:"
			// lines as they stand, as one who reads only those would;
			// ! finish checks that there is none.
			"finish": func(ts *testscript.TestScript, neg bool, args []string) {
				var cmds []string
				for _, l := range strings.Split(ts.ReadFile("stdout"), "\n") {
					if strings.HasPrefix(l, "to finish: ") {
						cmds = append(cmds, l[strings.Index(l, ": sheets ")+2:])
					}
				}
				if neg != (len(cmds) == 0) {
					ts.Fatalf("%d things to finish:\n%s", len(cmds), strings.Join(cmds, "\n"))
				}
				for _, c := range cmds {
					ts.Check(ts.Exec("sh", "-c", c))
				}
			},
			// part prints a part of a workbook:
			// part book.xlsx xl/worksheets/sheet1.xml
			"part": func(ts *testscript.TestScript, neg bool, args []string) {
				if len(args) != 2 {
					ts.Fatalf("usage: part file name")
				}
				zr, err := zip.OpenReader(ts.MkAbs(args[0]))
				ts.Check(err)
				defer zr.Close()
				r, err := zr.Open(args[1])
				ts.Check(err)
				defer r.Close()
				_, err = io.Copy(ts.Stdout(), r)
				ts.Check(err)
			},
		},
	})
}
