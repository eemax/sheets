package cli

import (
	"bytes"
	"cmp"
	"fmt"
	"maps"
	"math/rand/v2"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"sync"
	"testing"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/xlsx"
)

// thinBooks are the workbooks the tests here change.
func thinBooks(t *testing.T) []string {
	t.Helper()
	var files []string
	for _, pattern := range []string{"../xlsx/testdata/*.xlsx", "../xlsx/testdata/edits/*.xlsx", "../xlsx/testdata/sight/*.xlsx", "../xlsx/testdata/follow/*.xlsx", "../fuzz/testdata/pool/*.xlsx"} {
		found, err := filepath.Glob(pattern)
		if err != nil {
			t.Fatal(err)
		}
		files = append(files, found...)
	}
	if only := os.Getenv("BOOK"); only != "" {
		files = slices.DeleteFunc(files, func(f string) bool { return !strings.Contains(f, only) })
	}
	return files
}

// thinActs are acts of the hand on a sheet, by kind; at is where it holds something.
func thinActs(sheet string, at grid.Range) map[string][][]string {
	q := grid.QuoteSheet(sheet)
	r, c := (at.R1+at.R2+1)/2, (at.C1+at.C2+1)/2
	col := grid.ColName(c)
	return map[string][][]string{
		"view": {
			{"view", sheet, "--freeze", "B2"},
			{"view", sheet, "--hide", col + ":" + col},
			{"view", sheet, "--hide", fmt.Sprintf("%d:%d", r, r+1)},
			{"view", sheet, "--show", fmt.Sprintf("%d:%d", at.R1, at.R2+3)},
			{"view", sheet, "--gridlines", "off"},
			{"view", sheet, "--zoom", "120"},
			{"view", sheet, "--active"},
		},
		"rows": {
			{"rows", "insert", fmt.Sprintf("%s!%d", q, r)},
			{"rows", "insert", fmt.Sprintf("%s!%d:%d", q, at.R1+1, at.R1+3)},
			{"rows", "delete", fmt.Sprintf("%s!%d", q, r)},
			{"rows", "delete", fmt.Sprintf("%s!%d:%d", q, at.R2, at.R2+2)},
		},
		"cols": {
			{"cols", "insert", q + "!" + col},
			{"cols", "delete", q + "!" + col},
		},
		"style": {
			{"style", q + "!" + grid.CellName(r, c), "bold"},
			{"style", q + "!" + col + ":" + col, "bold"},
			{"style", fmt.Sprintf("%s!%d:%d", q, r, r), "fill=yellow"},
			{"style", fmt.Sprintf("%s!%d:%d", q, r, r+1), "height=31"},
			{"style", q + "!" + grid.CellName(at.R2+4, at.C2+2) + ":" + grid.CellName(at.R2+5, at.C2+3), "fill=yellow", "border=thin"},
			{"style", q + "!" + grid.CellName(at.R1, at.C1) + "," + grid.CellName(r, c) + "," + grid.CellName(at.R2, at.C2), "plain", "italic"},
		},
		"link": {
			{"link", q + "!" + grid.CellName(r, c), "https://example.com/a"},
			{"link", q + "!" + grid.CellName(at.R2+3, at.C2+2), "https://example.com/b"},
			{"link", q + "!" + grid.CellName(r, c+1), "https://example.com/c", "--text", " a <word> & another"},
		},
		"note": {{"note", q + "!" + grid.CellName(r, c), "seen"}},
		"fill": {
			{"fill", q + "!" + grid.CellName(r, c) + ":" + grid.CellName(r+4, c)},
			{"fill", q + "!" + grid.CellName(at.R2, at.C1) + ":" + grid.CellName(at.R2, at.C2+2)},
			{"fill", q + "!" + grid.CellName(at.R1+1, at.C2+2) + ":" + grid.CellName(at.R1+5, at.C2+2), "2026-01-31"},
			{"fill", q + "!" + grid.CellName(at.R1, at.C2+2), "3", "--step", "2", "--count", "9"},
			{"fill", q + "!" + grid.CellName(at.R1+1, at.C1), "Jan", "--count", "5", "--right"},
			{"fill", q + "!" + grid.CellName(at.R2+2, at.C1), "=ROW()*2", "--count", "4"},
			{"replace", "a", "o", sheet},
			{"replace", "1", "2", sheet, "--formulas"},
		},
		"rules": {
			{"cond", q + "!" + col + fmt.Sprintf("%d:", at.R1) + col + strconv.Itoa(at.R2), ">3", "fill=yellow"},
			{"validate", q + "!" + col + fmt.Sprintf("%d:", at.R1) + col + strconv.Itoa(at.R2), "whole", ">= 0"},
			{"rows", "group", fmt.Sprintf("%s!%d:%d", q, r, r+1)},
			{"cols", "group", q + "!" + col + ":" + col, "--fold"},
		},
		"things": {
			{"table", "add", q + "!" + at.String(), "Zz_1"},
			{"chart", "add", q + "!" + at.String()},
			{"fmt", sheet},
		},
		"sort": {
			{"sort", q + "!" + at.String(), col},
			{"sort", q + "!" + at.String(), grid.ColName(at.C2) + ":desc", col},
			{"sort", q + "!" + grid.Range{R1: at.R1 + 1, C1: at.C1, R2: at.R2, C2: at.C2}.String(), grid.ColName(at.C1) + ":desc"},
			{"sort", q + "!" + grid.Range{R1: at.R1, C1: c, R2: at.R2, C2: min(c+1, at.C2)}.String(), col + ":desc"},
			{"sort", q + "!" + grid.ColName(at.C1) + ":" + grid.ColName(at.C2), col + ":desc"},
		},
		"block": {
			{"clear", q + "!" + grid.CellName(r, c) + ":" + grid.CellName(r+2, c+1)},
			{"copy", q + "!" + grid.CellName(r, c) + ":" + grid.CellName(r+2, c+1), q + "!" + grid.CellName(at.R2+3, at.C2+2)},
			{"move", q + "!" + grid.CellName(r, c) + ":" + grid.CellName(r+2, c+1), q + "!" + grid.CellName(at.R2+3, at.C2+2)},
		},
	}
}

// TestThinAsFile does acts of the hand on the test workbooks without the rows of their
// files, and holds the version each leaves to the file the same command makes.
func TestThinAsFile(t *testing.T) {
	kinds := strings.Fields(os.Getenv("ACTS"))
	seed, _ := strconv.ParseUint(cmp.Or(os.Getenv("SEED"), "1"), 10, 64)
	var mu sync.Mutex
	thin, whys := map[string]int{}, map[string]int{}
	t.Cleanup(func() {
		for k, n := range whys {
			t.Logf("%4d the full way: %s", n, k)
		}
		t.Logf("without rows: %v", thin)
	})
	files := thinBooks(t)
	for i, file := range files {
		// Every selected workbook tries every act family. Include a simple grid
		// and one with arrays even on turns consisting mostly of awkward files.
		if !testwork.Take(i, len(files)) && filepath.Base(file) != "aud_plain.xlsx" && filepath.Base(file) != "arrays_inside.xlsx" {
			continue
		}
		t.Run(filepath.Base(filepath.Dir(file))+"/"+filepath.Base(file), func(t *testing.T) {
			t.Parallel()
			st := xlsx.NewState(mustRead(t, file))
			wb, err := st.Grid()
			if err != nil {
				t.Skip(err)
			}
			// Once saved by sheets, its formulas have their results.
			if first, _, err := runOn("a.xlsx", st, []HeldStep{{Args: []string{"view", wb.Sheets[0].Name, "--zoom", "90"}}}, nil, runKind{again: true}); err == nil {
				st = first.After
			}
			pick := rand.New(rand.NewPCG(seed, uint64(len(file)))) // of each kind one act, or all of them with ALL=1
			for i, sh := range wb.Sheets {
				if i > 2 {
					break
				}
				at := sh.Used()
				if at.Empty() {
					continue
				}
				all := thinActs(sh.Name, at)
				for _, kind := range slices.Sorted(maps.Keys(all)) {
					acts := all[kind]
					if len(kinds) > 0 && !slices.Contains(kinds, kind) {
						continue
					}
					// One small grid tries every command inside each family,
					// including the alternatives which share a family.
					if os.Getenv("ALL") == "" && filepath.Base(file) != "aud_plain.xlsx" {
						acts = [][]string{acts[pick.IntN(len(acts))]}
					}
					for _, args := range acts {
						run, by, err := runOn("a.xlsx", st, []HeldStep{{Args: args}}, nil, runKind{thin: true})
						if why := by.Why(); why != "" {
							mu.Lock()
							whys[why]++
							mu.Unlock()
							continue
						}
						full, _, err2 := runOn("a.xlsx", st, []HeldStep{{Args: args}}, nil, runKind{again: true})
						if (err != nil) != (err2 != nil) || err != nil && err.Error() != err2.Error() {
							t.Errorf("%q: %v, the full way %v", args, err, err2)
							if fault.Is(err) {
								t.Logf("%+v", err)
							}
							continue
						}
						if err == nil && !run.After.Unwritten() {
							mu.Lock()
							whys["kept: "+by.Kept()]++
							mu.Unlock()
						}
						if err != nil || !run.After.Unwritten() {
							continue
						}
						mu.Lock()
						thin[kind]++
						mu.Unlock()
						run.tell()
						if pick.IntN(2) == 0 { // and one that was put aside, made again before its file is
							run.After.PutAside()
							_, err1 := run.After.Grid()
							_, err2 := run.After.Sight()
							if err := cmp.Or(err1, err2); err != nil {
								t.Errorf("%q, put aside: %v", args, err)
							}
						}
						written := mustData(t, run.After)
						if err := run.After.AsFile(written); err != nil {
							t.Errorf("%q: %v", args, err)
						}
						if !thinOnDisk(args) {
							continue
						}
						// Its file has the rows of the one before, not those the editor writes.
						b := mustData(t, full.After)
						// AsFile opens a new workbook for every comparison.
						// Both saves have run. Identical bytes just passed it.
						if !bytes.Equal(b, written) {
							if err := run.After.AsFile(b); err != nil {
								t.Errorf("%q, the full way: %v", args, err)
							}
						}
						_, by, _ = runOn("a.xlsx", st, []HeldStep{{Args: args}}, nil, runKind{thin: true, again: true, files: true})
						mu.Lock()
						if why := by.Why(); why != "" {
							whys["to write its file: "+why]++
						} else {
							thin["written around its rows"]++
						}
						mu.Unlock()
					}
				}
			}
		})
	}
}

func mustData(t *testing.T, st *xlsx.State) []byte {
	t.Helper()
	data, err := st.Data()
	if err != nil {
		t.Fatal(err)
	}
	return data
}
