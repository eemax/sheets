package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// A refusal has to come before the writer can shorten anything, not from
// looking at what it wrote. The latter would pass for a valid workbook.
func TestImportLimits(t *testing.T) {
	dir := t.TempDir()
	dst := filepath.Join(dir, "out.xlsx")
	if out, code := runCLI("original\n", "write", dst, "Keep"); code != 0 {
		t.Fatal(out)
	}
	before := mustRead(t, dst)
	try := func(from string, wants []string, args ...string) {
		t.Helper()
		out, code := runCLI("", args...)
		if code == 0 || len(out) > 650 {
			t.Fatalf("%s: exit %d: %.500s", args[0], code, out)
		}
		for _, want := range append(wants, filepath.Base(from)) {
			if !strings.Contains(out, want) {
				t.Errorf("missing %q: %s", want, out)
			}
		}
		if !bytes.Equal(before, mustRead(t, dst)) {
			t.Fatal("changed the destination")
		}
	}
	for _, tt := range []struct {
		data string
		want []string
	}{
		{"a,b\n1," + strings.Repeat("x", 32760) + "0123456789END", []string{"src!B2", "32773", "32,767", "split"}},
		{"a,b\n1," + strings.Repeat("😀", 16384), []string{"src!B2", "32768", "32,767", "split"}},
		{strings.Repeat("x,", 16384) + "end", []string{"16385", "16384", "split"}},
	} {
		src := filepath.Join(dir, "src.csv")
		if err := os.WriteFile(src, []byte(tt.data), 0600); err != nil {
			t.Fatal(err)
		}
		try(src, tt.want, "convert", src, dst, "--replace", "--json")
		try(src, tt.want, "sheet", "copy", dst, "src", "New", "--from", src)
	}
	// A shared string, not an inline string, from another producer.
	src := filepath.Join(dir, "src.xlsx")
	fresh := filepath.Join(dir, "fresh.xlsx")
	if out, code := runCLI("sample\n", "write", src, "Source"); code != 0 {
		t.Fatal(out)
	}
	eachPart(t, src, func(name string, b []byte) []byte {
		if name == "xl/sharedStrings.xml" || name == "xl/worksheets/sheet1.xml" {
			b = bytes.ReplaceAll(b, []byte("sample"), bytes.Repeat([]byte("A"), 32768))
		}
		return b
	})
	try(src, []string{"A1", "32768", "32,767"}, "sheet", "copy", dst, "Source", "--from", src)

	// The last unit fits, including a supplementary character. CSV to
	// CSV, meanwhile, is not limited to what fits in a workbook.
	long := strings.Repeat("😀", 16) + ".tsv"
	data := strings.Repeat("😀", 16383) + "z"
	from := filepath.Join(dir, long)
	if err := os.WriteFile(from, []byte(data), 0600); err != nil {
		t.Fatal(err)
	}
	name := strings.Repeat("😀", 15)
	for _, args := range [][]string{{"convert", from, fresh}, {"sheet", "copy", dst, name, "--from", from, "--json"}} {
		if out, code := runCLI("", args...); code != 0 || !strings.Contains(out, "32 characters") || !strings.Contains(out, "shortened") {
			t.Fatalf("%s: exit %d: %s", args[0], code, out)
		}
	}
	for _, file := range []string{dst, fresh} {
		wb, err := xlsx.Read(file)
		if err != nil || wb.Sheet(name) == nil || wb.Sheet(name).Get(1, 1).Text != data {
			t.Fatalf("did not keep the text in %s: %v", file, err)
		}
	}
	csv := filepath.Join(dir, "also.tsv")
	if err := os.WriteFile(from, []byte(data+"!"), 0600); err != nil {
		t.Fatal(err)
	}
	if out, code := runCLI("", "convert", from, csv); code != 0 || string(mustRead(t, csv)) != data+"!" {
		t.Fatal(out)
	}
}

// The editor should name both the file and the limit, without repeating a
// huge input in its answer. Neither editor may commit a partial change.
func TestEntryLimits(t *testing.T) {
	file := filepath.Join(t.TempDir(), "limits.xlsx")
	if out, code := runCLI("keep\n", "write", file, "S"); code != 0 {
		t.Fatal(out)
	}
	before := mustRead(t, file)
	name := strings.Repeat("😀", 16)
	for _, stream := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", stream)
		for _, tt := range []struct {
			args []string
			want []string
		}{
			{[]string{"set", file, "S!A1", strings.Repeat("a", 32768)}, []string{"32768", "32,767", "split"}},
			{[]string{"set", file, "S!A1", "=1" + strings.Repeat(" ", 8189) + "+1"}, []string{"8193", "8192", "split"}},
			{[]string{"sheet", "add", file, name}, []string{"32 characters", "31", "shorten"}},
			{[]string{"sheet", "rename", file, "S", name}, []string{"32 characters", "31", "shorten"}},
			{[]string{"sheet", "copy", file, "S", name}, []string{"32 characters", "31", "shorten"}},
			{[]string{"note", file, "S!A1", strings.Repeat("😀", 16001)}, []string{"32002", "32,000", "shorten"}},
			{[]string{"note", file, "S!A1", "note", "--author", strings.Repeat("😀", 128)}, []string{"author", "256", "255", "shorten"}},
			{[]string{"link", file, "S!A1", "https://example.org/" + strings.Repeat("x", 2060)}, []string{"2080", "2079", "shorten"}},
			{[]string{"link", file, "S!A1", "https://example.org/", "--tip", strings.Repeat("😀", 128)}, []string{"tip", "256", "255", "shorten"}},
			{[]string{"script", file, "-e", `workbook.getWorksheet("S").getRange("A1").setHyperlink({address:"https://example.org/"+ "a".repeat(2060)})`}, []string{"2080", "2079", "shorten"}},
		} {
			out, code := runCLI("", tt.args...)
			if code == 0 || len(out) > 600 {
				t.Errorf("%s/%s: exit %d: %.350s", stream, tt.args[0], code, out)
			}
			for _, want := range append(tt.want, "limits.xlsx") {
				if !strings.Contains(out, want) {
					t.Errorf("%s/%s missing %q: %.350s", stream, tt.args[0], want, out)
				}
			}
			if !bytes.Equal(before, mustRead(t, file)) {
				t.Fatalf("%s/%s changed the file", stream, tt.args[0])
			}
		}
		out, code := runCLI("a\tb\n", "write", file, "S!XFD1")
		if code == 0 || !strings.Contains(out, "limits.xlsx") || !strings.Contains(out, "16385") || !strings.Contains(out, "split") || !bytes.Equal(before, mustRead(t, file)) {
			t.Errorf("%s: write past the edge: %s", stream, out)
		}
	}
}

func TestConvertControlText(t *testing.T) {
	d := t.TempDir()
	src, dst := filepath.Join(d, "text.csv"), filepath.Join(d, "book.xlsx")
	value := strings.Repeat("a", 32767-len("_x0001_\a&")) + "_x0001_\a&"
	if err := os.WriteFile(src, []byte("a,b\n1,"+value), 0600); err != nil {
		t.Fatal(err)
	}
	for _, args := range [][]string{{"convert", src, dst}, {"sheet", "copy", dst, "text", "New", "--from", src}} {
		if out, code := runCLI("", args...); code != 0 {
			t.Fatal(out)
		}
		wb, err := xlsx.Read(dst)
		if err != nil {
			t.Fatal(err)
		}
		for _, s := range wb.Sheets {
			if got := s.Get(2, 2).Text; got != value {
				t.Fatalf("%s: got %d bytes, want %d", s.Name, len(got), len(value))
			}
		}
	}
}
