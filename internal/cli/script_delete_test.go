package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/work"
)

func TestScriptScatteredDeletes(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "data.xlsx")
			run := func(in string, args ...string) string {
				out, code := runCLI(in, args...)
				if code != 0 {
					t.Fatalf("%v: %s", args, out)
				}
				return out
			}
			run("Key\tN\tTwice\na\t1\t=B2*2\na\t2\t=B3*2\nb\t3\t=B4*2\na\t4\t=B5*2\na\t5\t=B6*2\nc\t6\t=B7*2\nc\t7\t=B8*2\nd\t8\t=B9*2\n", "write", file, "Data!A1")
			run("", "set", file, "Other!A1", "=SUM(Data!C3:C8)", "Other!A2", "=Data!B5", "Other!A3", "=Data!B9")
			run("", "table", "add", file, "Data!A1:C9", "Sales")
			data := mustRead(t, file)
			for _, code := range []string{
				"sheet.getUsedRange().removeDuplicates([0],true)",
				"for(const row of [8,6,5,3]) sheet.getCell(row-1,0).getEntireRow().delete()",
				"for(const row of [8,6,5,3]) sheet.getRangeByIndexes(row-1,0,1,3).delete('Up')",
			} {
				if err := os.WriteFile(file, data, 0600); err != nil {
					t.Fatal(err)
				}
				out := run("", "script", file, "-e", `const sheet=workbook.getWorksheet('Data'); `+code+`;
					console.log(sheet.getUsedRange().getValues())
					console.log(workbook.getWorksheet('Other').getUsedRange().getFormulas())
					console.log(workbook.getWorksheet('Other').getUsedRange().getValues())
					console.log(workbook.getTable('Sales').getRowCount())
					sheet.getRange("4:4").delete()
					sheet.getRange("2:2").delete()
					sheet.getRange("B3").setValue(9)
				`)
				for _, want := range []string{`["a",1,2],["b",3,6],["c",6,12],["d",8,16]`, `=SUM(Data!C3:C4)`, `=Data!#REF!`, `=Data!B5`, `[[18],["#REF!"],[8]]`, "\n4\n"} {
					if !strings.Contains(out, want) {
						t.Errorf("%s: want %s, got %s", code, want, out)
					}
				}
				out = run("", "script", file, "-e", `console.log(workbook.getWorksheet("Data").getUsedRange().getValues())`)
				if !strings.Contains(out, `["b",3,6],["d",9,18]`) {
					t.Errorf("%s: %s", code, out)
				}
			}
			// A read of a formula above the cuts is not a read of a constant.
			// A refused table edit is thrown at delete itself, not at that read.
			if err := os.WriteFile(file, data, 0600); err != nil {
				t.Fatal(err)
			}
			run("", "set", file, "Data!C2", "=SUM(B2:B9)")
			out := run("", "script", file, "-e", `
				const sheet=workbook.getWorksheet("Data")
				sheet.getRange("8:8").delete()
				sheet.getRange("6:6").delete()
				console.log(sheet.getRange("C2").getValue())
				sheet.getRange("5:5").delete()
				sheet.getRange("3:3").delete()
				try { sheet.getRange("1:1").delete() }
				catch (e) { console.log("refused") }
				console.log(sheet.getRange("C2").getValue())
			`)
			if !strings.Contains(out, "24\nrefused\n18\n") {
				t.Fatal(out)
			}

		})
	}
}

// Stop inside a native workbook call, not as JavaScript gets control back.
// No wall-clock assertion: even on a busy machine the work must be told
// to stop and the caller must be able to go on with the unchanged file.
func TestScriptNativeTimeout(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("1\n", "write", file, "S!A1"); code != 0 {
		t.Fatal(out)
	}
	before := mustRead(t, file)
	w := work.New(time.Hour)
	w.Run(func() {
		var stopped atomic.Bool
		func() {
			defer work.Polled(func() {
				if child := work.Now(); child != nil && child != w && stopped.CompareAndSwap(false, true) {
					select {
					case <-work.Context().Done():
					case <-time.After(5 * time.Second):
						t.Error("the script did not end its workbook call")
					}
				}
			})()
			out, code := runCLI("", "script", file, "--timeout", "100ms", "-e", `workbook.getActiveWorksheet().getRange("A1:A10000").setValue(12)`)
			if !stopped.Load() || code == 0 || !strings.Contains(out, "longer than 100ms (--timeout); nothing was saved") {
				t.Errorf("stopped %t: %s", stopped.Load(), out)
			}
		}()
		work.Poll()
		if !bytes.Equal(before, mustRead(t, file)) {
			t.Fatal("saved a timed out edit")
		}
	})
}
