package xlsx

import (
	"bufio"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// typedAnswer is a line of testdata/typed_formats.txt.
type typedAnswer struct {
	id                  int // -1: the format was given by its code
	code, typed, answer string
}

func typedAnswers(t *testing.T) []typedAnswer {
	t.Helper()
	f, err := os.Open("testdata/typed_formats.txt")
	must(t, err)
	defer f.Close()
	var out []typedAnswer
	for sc := bufio.NewScanner(f); sc.Scan(); {
		if strings.HasPrefix(sc.Text(), "# ") && !strings.Contains(sc.Text(), "\t") || sc.Text() == "#" {
			continue
		}
		c := strings.Split(sc.Text(), "\t")
		if len(c) != 4 {
			t.Fatalf("a line of %d parts: %q", len(c), sc.Text())
		}
		a := typedAnswer{-1, c[1], c[2], c[3]}
		if c[0] != "-" {
			a.id, err = strconv.Atoi(c[0])
			must(t, err)
		}
		out = append(out, a)
	}
	if len(out) != 454 {
		t.Fatalf("%d answers, want 454", len(out))
	}
	return out
}

// percentWaits are the formats over which sheets still makes a percent of 5%
// where Excel, asked by script, keeps them: see percentOverChosen.
var percentWaits = []string{
	"0", "0.00", "#,##0", "#,##0.00", // ids 1 to 4
	"#,##0_);(#,##0)", "#,##0_);[Red](#,##0)", "#,##0.00_);(#,##0.00)", "#,##0.00_);[Red](#,##0.00)", // 37 to 40
	"$#,##0.00", "#,##0.00 [$kr-41D]", `0 "pcs"`,
}

// typedAsText is what Excel reads as a number and sheets as text, on
// purpose (see input.Parse): the format is left as it is.
var typedAsText = []string{"7/1/2026", "1e3", "1 1/2"}

// Both editors keep and replace the number format of a cell typed over as
// Excel does: given by its id or by its code, in a cell that held something,
// in an empty one, and in one that takes its look from the rows above it.
func TestTypedOverFormats(t *testing.T) {
	answers := typedAnswers(t)
	f := excelize.NewFile()
	defer f.Close()
	for _, s := range []string{"Held", "Empty", "Below"} {
		_, err := f.NewSheet(s)
		must(t, err)
	}
	type cell struct {
		sheet    string
		row, col int
	}
	type asked struct {
		typedAnswer
		cells []cell
		was   int // the cells' style
	}
	var all []asked
	n := 0
	for _, a := range answers {
		for _, custom := range []bool{false, true} {
			if a.id < 0 && !custom {
				continue
			}
			id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &a.code})
			must(t, err)
			if !custom { // excelize makes none of ids 5 to 8
				xf, n := f.Styles.CellXfs.Xf[id], a.id
				xf.NumFmtID = &n
				f.Styles.CellXfs.Xf = append(f.Styles.CellXfs.Xf, xf)
				id = len(f.Styles.CellXfs.Xf) - 1
				f.Styles.CellXfs.Count = id + 1
			}
			n++
			cells := []cell{{"Held", n, 1}, {"Empty", n, 1}, {"Below", 6, n}}
			for _, c := range cells {
				first := c.row
				if c.sheet == "Below" {
					first = 1
				}
				for row := first; row <= c.row; row++ {
					at := grid.CellName(row, c.col)
					if c.sheet == "Below" && row == c.row {
						continue
					}
					if c.sheet != "Empty" {
						must(t, f.SetCellValue(c.sheet, at, 1))
					}
					must(t, f.SetCellStyle(c.sheet, at, at, id))
				}
			}
			if got := newXfs(f).code(id); (got == "General") != (a.code == "General") {
				t.Fatalf("%s (id %d) was made as %s", a.code, a.id, got)
			}
			all = append(all, asked{a, cells, id})
		}
	}
	buf, err := f.WriteToBuffer()
	must(t, err)
	before := newXfs(f)
	waited := map[string]bool{}
	for _, editor := range []string{"full", "stream"} {
		t.Run(editor, func(t *testing.T) {
			path := filepath.Join(t.TempDir(), "t.xlsx")
			var ed oracleEditor
			var err error
			if editor == "full" {
				ed, err = OpenEditorData(path, buf.Bytes())
			} else {
				ed, err = OpenAuto(path, buf.Bytes())
			}
			must(t, err)
			for _, a := range all {
				if editor == "stream" && a.code == "@" {
					continue // text: the full editor's (asked of it alone)
				}
				for _, c := range a.cells {
					must(t, ed.Set(c.sheet, c.row, c.col, input.Parse(a.typed, false)))
				}
			}
			out, err := ed.Render()
			must(t, err)
			if a, ok := ed.(*Auto); ok && !a.Streaming() {
				t.Fatal("the full editor took over")
			}
			must(t, os.WriteFile(path, out, 0o644))
			g, err := excelize.OpenFile(path)
			must(t, err)
			defer g.Close()
			after := newXfs(g)
			for _, a := range all {
				v := input.Parse(a.typed, false)
				want := before.code(a.was)
				switch {
				case slices.Contains(typedAsText, a.typed):
					if v.Kind != grid.Text {
						t.Fatalf("%s is no text now: hold it to Excel's answer", a.typed)
					}
				case v.Fmt.Kind == grid.Percent && slices.Contains(percentWaits, a.code):
					if a.answer != "=" {
						t.Fatalf("%s over %s: Excel's answer is %s", a.typed, a.code, a.answer)
					}
					waited[a.code] = true
					want = plainCode(style.NumFmt(v.Fmt, false))
				case !strings.HasPrefix(a.answer, "="):
					// Of Excel's kind, in sheets' own code.
					if k := grid.ClassifyFormat(a.answer).Kind; k != v.Fmt.Kind {
						t.Errorf("%s is a %s, to Excel a %s", a.typed, v.Fmt.Kind, k)
					}
					want = plainCode(style.NumFmt(v.Fmt, false))
				}
				if a.code == "@" {
					if editor == "stream" {
						continue
					}
					if typ, err := g.GetCellType(a.cells[0].sheet, grid.CellName(a.cells[0].row, a.cells[0].col)); err != nil || v.Fmt.Kind != grid.General && typ != excelize.CellTypeSharedString {
						t.Errorf("%s typed in a text cell is no text (%v, %v)", a.typed, typ, err)
					}
				}
				for _, c := range a.cells {
					id, err := g.GetCellStyle(c.sheet, grid.CellName(c.row, c.col))
					must(t, err)
					if got := after.code(id); got != want {
						t.Errorf("%s typed over %s (id %d) in %s!%s leaves %s, want %s (Excel: %s)", a.typed, a.code, a.id, c.sheet, grid.CellName(c.row, c.col), got, want, a.answer)
					}
				}
			}
		})
	}
	if len(waited) != len(percentWaits) {
		t.Errorf("percents held back over %d formats, %d listed", len(waited), len(percentWaits))
	}
}

// What is said of a value under the format its cell keeps.
func TestNotShown(t *testing.T) {
	for _, tc := range []struct{ typed, code, shows, as string }{
		// Shown as typed, or as good as.
		{"2026-07-01", "dd/mm/yyyy", "", ""},
		{"2026-07-01", "yyyy-mm-dd hh:mm", "", ""},
		{"2026-07-01", "mmm-yy", "", ""},
		{"2026-07-01 00:00", "dd/mm/yyyy", "", ""},
		{"14:30", "h:mm AM/PM", "", ""},
		{"14:30", "[h]:mm", "", ""},
		{"14:00", "h AM/PM", "", ""},
		{"00:05:30", "mm:ss", "", ""},
		{"5%", "0.00%", "", ""},
		{"$5", "$#,##0.00", "", ""},
		{"250 kr", "#,##0.00 [$kr-41D]", "", ""},
		{"1,234", "$#,##0.00", "", ""},
		{"1,234.56", "0", "", ""},
		{"1234.5", "0", "", ""},
		{"46204", "yyyy-mm-dd", "", ""}, // a script's date
		{"new", "0.00", "", ""},
		// Not.
		{"2026-07-01", "0.00", "46204.00", "yyyy-mm-dd"},
		{"2026-07-15", "mmm-yy", "Jul-26", "yyyy-mm-dd"},
		{"2026-07-01", "d-mmm", "1-Jul", "yyyy-mm-dd"},
		{"2026-07-01", "@", "46204", "yyyy-mm-dd"},
		{"2026-07-01", "[h]:mm", "1108896:00", "yyyy-mm-dd"},
		{"2026-07-01 14:30", "yyyy-mm-dd", "2026-07-01", "yyyy-mm-dd hh:mm"},
		{"2026-07-01 14:30:15", "yyyy-mm-dd", "2026-07-01", "yyyy-mm-dd hh:mm:ss"},
		{"14:30", "yyyy-mm-dd", "1900-01-00", "hh:mm"},
		{"14:30", "yyyy-mm-dd hh:mm", "1900-01-00 14:30", "hh:mm"},
		{"14:30", "mm:ss", "30:00", "hh:mm"},
		{"14:30:15", "h:mm", "14:30", "hh:mm:ss"},
		{"5%", "yyyy-mm-dd", "1900-01-00", "0%"},
		{"2.5%", "0%", "3%", "0.0%"},
		{"5%", ";;;", "", "0%"},
		{"$5", "0.00", "5.00", `"$"#,##0_);("$"#,##0)`},
		{"$5", "#,##0.00 [$kr-41D]", "5.00 kr", `"$"#,##0_);("$"#,##0)`},
		{"1,234", "0%", "123400%", "#,##0_);(#,##0)"},
		{"1,234", "yyyy-mm-dd", "1903-05-18", "#,##0_);(#,##0)"},
		{"2026-07-01 14:30:15", "yyyy-mm-dd hh:mm", "2026-07-01 14:30", "yyyy-mm-dd hh:mm:ss"},
		// A plain number: another to a reader, not one rounded.
		{"5", "0%", "500%", "General"},
		{"0.05", "0%", "", ""},
		{"1", "0%", "", ""},
		{"5", "yyyy-mm-dd", "1900-01-05", "General"},
		{"73051", "yyyy-mm-dd", "2100-01-01", "General"},
		{"5", "h:mm", "0:00", "General"},
		{"0.5", "h:mm", "", ""},
		{"36", "[h]:mm", "864:00", "General"},
		{"1.5", "[h]:mm", "", ""},
		{"0", "[h]:mm", "", ""},
		{"5", ";;;", "", "General"},
		{"5000", "#,##0,", "5", "General"},
		{"5000", `0.0,"k"`, "5.0k", "General"},
		{"5000", "#,##0.00", "", ""},
		{"5.4", "0", "", ""},
		{"5", "0.00E+00", "", ""},
		{"5", "@", "", ""},
	} {
		f := excelize.NewFile()
		id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &tc.code})
		must(t, err)
		k, ok := newXfs(f).notShown("S", 1, 1, id, input.Parse(tc.typed, false), true, false)
		if ok != (tc.as != "") || ok && (k.Shows() != tc.shows || AsTyped(k.Typed) != tc.as) {
			t.Errorf("%s under %s: %v, shows %q, as typed %q; want %q, %q", tc.typed, tc.code, ok, k.Shows(), AsTyped(k.Typed), tc.shows, tc.as)
		}
		f.Close()
	}
}
