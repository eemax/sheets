package cli

import (
	"math/rand"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/cache"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
)

// Keep the workbook over the parsed-cache threshold after each save without
// making the test depend on how long a large sheet takes to calculate.
func TestCachedLeftOutOnDisk(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "on")
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	set := func(t *testing.T, at, value string) {
		t.Helper()
		if out, code := runCLI("", "set", file, at, value); code != 0 {
			t.Fatal(out)
		}
	}
	set(t, "D!A1:A10", "5")
	parts, order := partsOf(t, mustRead(t, file))
	const part = "xl/embeddings/data.bin"
	payload := make([]byte, cache.MinSize+1024)
	rand.New(rand.NewSource(1)).Read(payload)
	parts[part] = string(payload)
	parts["[Content_Types].xml"] = strings.Replace(parts["[Content_Types].xml"], "</Types>", `<Override PartName="/`+part+`" ContentType="application/octet-stream"/></Types>`, 1)
	large := zipOf(t, parts, append(order, part))

	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			writeText(t, file, string(large))
			work.In(work.New(time.Nanosecond), func() {
				set(t, "D!E1:E10", "=STDEV.P(A$1:A1)")
			})
			// Read each save into the cache, so the next edit opens it
			// from there, not by parsing the stamp again.
			pending := func(g1 float64) {
				t.Helper()
				data := mustRead(t, file)
				wb, err := xlsx.ReadBytes(data)
				if err != nil {
					t.Fatal(err)
				}
				if _, ok := cache.Get(cache.Key("xlsx", data)); !ok || len(data) <= cache.MinSize {
					t.Fatalf("%d-byte workbook not cached", len(data))
				}
				sh := wb.Sheet("D")
				if got := sh.Get(1, 7).Num; got != g1 {
					t.Fatalf("G1=%g, want %g", got, g1)
				}
				for r := 1; r <= 10; r++ {
					c := sh.Get(r, 5)
					if !wb.Late || c.Formula == "" || c.Kind != grid.Empty || !c.Pending {
						t.Fatalf("late=%v, E%d=%+v", wb.Late, r, c)
					}
				}
			}
			pending(0)
			set(t, "D!G1", "3")
			pending(3)
			set(t, "D!G1", "4")
			pending(4)
		})
	}
}
