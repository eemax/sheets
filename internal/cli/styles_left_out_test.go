package cli

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
)

// stylesLeftOut are what a small generator may leave out of a workbook's styles, by
// the format's own schema or not, and what then stands there.
var stylesLeftOut = []struct {
	what string
	out  *regexp.Regexp
	in   string
}{
	{"no fonts", regexp.MustCompile(`(?s)<fonts.*?</fonts>`), ""},
	{"no fills", regexp.MustCompile(`(?s)<fills.*?</fills>`), ""},
	{"no borders", regexp.MustCompile(`(?s)<borders.*?</borders>`), ""},
	{"no cellStyleXfs", regexp.MustCompile(`(?s)<cellStyleXfs.*?</cellStyleXfs>`), ""},
	{"no cellXfs", regexp.MustCompile(`(?s)<cellXfs.*?</cellXfs>`), ""},
	{"no cellStyles", regexp.MustCompile(`(?s)<cellStyles.*?</cellStyles>`), ""},
	{"no numFmts", regexp.MustCompile(`(?s)<numFmts.*?</numFmts>`), ""},
	{"no dxfs", regexp.MustCompile(`(?s)<dxfs.*?</dxfs>`), ""},
	{"no tableStyles", regexp.MustCompile(`(?s)<tableStyles[^>]*/>|<tableStyles.*?</tableStyles>`), ""},
	{"empty lists", regexp.MustCompile(`(?s)<(fonts|fills|borders|cellStyleXfs|cellStyles)\b.*?</(fonts|fills|borders|cellStyleXfs|cellStyles)>`), `<$1 count="0"/>`},
	{"a font that says nothing", regexp.MustCompile(`(?s)<font>.*?</font>`), `<font/>`},
	{"looks that say nothing", regexp.MustCompile(`(?s)<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>`), `<xf/>`},
	{"nothing at all", regexp.MustCompile(`(?s)(<styleSheet[^>]*)>.*</styleSheet>`), `$1/>`},
}

// partsWith is a workbook with a part changed.
func partsWith(t *testing.T, book []byte, part string, change func(string) string) []byte {
	t.Helper()
	r, err := zip.NewReader(bytes.NewReader(book), int64(len(book)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, f := range r.File {
		in, _ := f.Open()
		b, _ := io.ReadAll(in)
		in.Close()
		if f.Name == part {
			b = []byte(change(string(b)))
		}
		to, _ := w.Create(f.Name)
		to.Write(b)
	}
	w.Close()
	return out.Bytes()
}

// Every command there is does to a workbook whose styles leave something out what it
// does to one with all of it, with either editor: the same cells, or the same refusal.
func TestStylesLeftOutOfEveryCommand(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	whole := sightBook(t, "filter")
	var forms []string
	for _, c := range Commands() {
		forms = append(forms, sightForms[c.Name]...)
		if x := sightExempt[c.Name][0]; x != "" {
			forms = append(forms, x)
		}
	}
	forms = append(forms, "render B Data -o OUT.png", "convert B OUT.csv --sheet Data", "read B Data --json", "chart add B Data!A1:C9 --type pie --at H2")
	run := func(book []byte, form string) (code int, said string, after []byte) {
		defer func() {
			if p := recover(); p != nil {
				code, said = -1, fmt.Sprint("panic: ", p)
			}
		}()
		dir := t.TempDir()
		path := filepath.Join(dir, "book.xlsx")
		if err := os.WriteFile(path, book, 0o644); err != nil {
			t.Fatal(err)
		}
		var out bytes.Buffer
		for _, one := range strings.Split(form, "; ") {
			args, err := words.Texts(one)
			if err != nil {
				t.Fatal(err)
			}
			for i, a := range args {
				if a == "B" {
					args[i] = path
				}
				args[i] = strings.Replace(args[i], "OUT", filepath.Join(dir, "out"), 1)
			}
			code = Main(args, strings.NewReader(sightInput[form]), &out, &out)
		}
		after, _ = os.ReadFile(path)
		return code, out.String(), after
	}
	cells := func(b []byte) map[string]string {
		wb, err := xlsx.ReadBytes(b)
		if err != nil {
			return map[string]string{"cannot be read": err.Error()}
		}
		out := map[string]string{}
		for _, s := range wb.Sheets {
			s.Each(s.Used(), func(row, col int, c *grid.Cell) {
				if !c.IsEmpty() || c.Formula != "" {
					out[fmt.Sprintf("%s!%d,%d", s.Name, row, col)] = fmt.Sprint(c.Kind, c.Text, c.Num, c.Bool, c.Formula)
				}
			})
		}
		return out
	}
	var books [][]byte
	for _, l := range stylesLeftOut {
		book := whole
		if l.what == "no cellXfs" || l.what == "nothing at all" { // then no cell, row or column names a look
			for i := 1; i <= 4; i++ {
				book = partsWith(t, book, fmt.Sprintf("xl/worksheets/sheet%d.xml", i), func(s string) string {
					return regexp.MustCompile(` (s|style)="\d+"`).ReplaceAllString(s, "")
				})
			}
		}
		books = append(books, partsWith(t, book, "xl/styles.xml", func(s string) string {
			now := l.out.ReplaceAllString(s, l.in)
			if now == s {
				t.Logf("%s: the workbook has none", l.what)
			}
			return now
		}))
	}
	n := 0
	for i, form := range forms {
		for e, stream := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", stream)
			code, _, after := run(whole, form)
			want := cells(after)
			for k, l := range stylesLeftOut {
				if every := 3 * int(raceSlow); os.Getenv("ALL") == "" && (i+k+e)%every != 0 {
					continue // the others in a run with ALL=1
				}
				n++
				got, said, after := run(books[k], form)
				if got != code {
					t.Errorf("%s, stream %s, %s: exit %d, and %d with whole styles:\n%.300s", form, stream, l.what, got, code, said)
					continue
				}
				now := cells(after)
				for at, c := range want {
					if now[at] != c {
						t.Errorf("%s, stream %s, %s: %s is %q, want %q", form, stream, l.what, at, now[at], c)
						break
					}
				}
			}
		}
	}
	t.Logf("%d runs", n)
}
