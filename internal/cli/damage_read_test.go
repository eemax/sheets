package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestDamageRecovery(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	file, other := filepath.Join(dir, "data.xlsx"), filepath.Join(dir, "intact.xlsx")
	if out, code := runCLI("Fruit\tQty\nPear\t3\nPlum\t7\n", "write", other, "Sales!A1"); code != 0 {
		t.Fatal(out)
	}
	rewriteSheet(t, other, file, func(b []byte) []byte {
		return b[:bytes.LastIndex(b, []byte("</row>"))]
	})
	const sql = "select sum(Qty) as total from Sales"
	for _, args := range [][]string{{"read", file, "Sales!A1"}, {"info", file}, {"peek", file}, {"find", file, "Pear"}, {"lint", file}, {"diff", file, other}, {"query", file, sql}, {"query", file}, {"do", file}} {
		for _, flag := range []string{"", "--json"} {
			var stdout, stderr bytes.Buffer
			if flag != "" {
				args = append(args, flag)
			}
			code := Main(args, strings.NewReader("read Sales!A1\n"), &stdout, &stderr)
			if flag != "" {
				if !json.Valid(stdout.Bytes()) || !strings.Contains(stdout.String(), `"damage_warning"`) || !strings.Contains(stdout.String(), "Sales is damaged") {
					t.Errorf("%v: %d %.240s %.180s", args, code, stdout.String(), stderr.String())
				}
			} else if !strings.Contains(stderr.String(), "Sales is damaged") {
				t.Errorf("%v: %d %.240s %.180s", args, code, stdout.String(), stderr.String())
			}
		}
	}
	made := filepath.Join(dir, "out")
	bad, good := mustRead(t, file), mustRead(t, other)
	for _, args := range [][]string{
		{"query", file, sql, "--into", "Totals", "--leave-out-unknown"},
		{"query", other, "--with", "cut=" + file, "select sum(Qty) from cut.Sales", "--into", "Totals"},
		{"convert", file, made + ".csv", "--leave-out-unknown"},
		{"render", file, "-o", made + ".png"},
		{"sheet", "copy", other, "Sales", "Copy", "--from", file},
		{"check", other, "--against", file, "--receipt", made + ".md"},
	} {
		if out, code := runCLI("", args...); code != 1 || !strings.Contains(out, "Sales is damaged") {
			t.Errorf("%v: %d %.350s", args, code, out)
		}
		if !bytes.Equal(mustRead(t, file), bad) || !bytes.Equal(mustRead(t, other), good) {
			t.Fatalf("%v changed an input", args)
		}
	}
	for _, ext := range []string{".png", ".md", ".csv"} {
		if _, err := os.Stat(made + ext); !os.IsNotExist(err) {
			t.Errorf("created %s", made+ext)
		}
	}
}
