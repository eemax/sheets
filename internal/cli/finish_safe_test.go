package cli

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"html"
	"io"
	"maps"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/update"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
	"github.com/xuri/excelize/v2"
)

// TestMain can run one CLI invocation as a child process. In a test
// process Main replaces the save hooks on each call, so calls must be serial.
func TestMain(m *testing.M) {
	if os.Getenv("SHEETS_TEST_MAIN") != "" {
		os.Exit(Main(os.Args[1:], os.Stdin, os.Stdout, os.Stderr))
	}
	fault.Loud(true)
	update.Base = "http://127.0.0.1:1" // nobody is there: update --check is one of the commands tried
	os.Exit(xlsxtest.OwnCache(m.Run))
}

// TestFinishSafe holds every printed `to finish:` command to its line: over the
// test workbooks, and edits of every sheet that leave something to finish, it
// runs each command on the file the edit left and compares all there is. A
// command loses nothing, turns no result into an error, and changes no value,
// rule, name, chart or number format but what its kind of line names.
func TestFinishSafe(t *testing.T) {
	// Main replaces the journal and warning hooks on every call. Keep
	// books in separate processes, and run one command at a time inside
	// each book. A panic or race fails the book, even for a refused edit.
	if file := os.Getenv("SHEETS_FINISH_BOOK"); file != "" {
		finishSafe(t, file, func(kind string) { fmt.Println("tried", kind) })
		return
	}
	files, _ := filepath.Glob(filepath.Join("..", "xlsx", "testdata", "*.xlsx"))
	living, _ := filepath.Glob(filepath.Join("testdata", "*.xlsx"))
	if files = append(files, living...); len(files) < 60 {
		t.Fatalf("%d workbooks", len(files))
	}
	t.Setenv("SHEETS_UNDO", "off")
	kinds, ran := make(chan string, 1<<16), 0
	t.Run("books", func(t *testing.T) {
		for i, file := range files {
			if raceSlow > 1 && i%12 != 0 {
				continue
			}
			t.Run(strings.TrimSuffix(filepath.Base(file), ".xlsx"), func(t *testing.T) {
				t.Parallel()
				cmd := exec.Command(os.Args[0], "-test.run=^TestFinishSafe$")
				cmd.Env = append(os.Environ(), "SHEETS_FINISH_BOOK="+file, "GORACE=atexit_sleep_ms=0")
				out, err := cmd.CombinedOutput()
				if err != nil {
					t.Fatalf("%s: %v\n%s", file, err, out)
				}
				for line := range strings.SplitSeq(string(out), "\n") {
					if k, ok := strings.CutPrefix(line, "tried "); ok {
						kinds <- k
					}
				}
			})
		}
	})
	close(kinds)
	n := map[string]int{}
	for k := range kinds {
		n[k]++
		ran++
	}
	t.Logf("%d commands: %v", ran, n)
	if raceSlow > 1 {
		return
	}
	for _, k := range []string{"copy --look", "copy --borders", "copy --rules", "set", "set --raw", "name", "validate", "chart", "chart --title", "sheet redate", "filter"} {
		if n[k] == 0 {
			t.Errorf("no command of the kind %q was tried", k)
		}
	}
}

type safeEdit struct {
	name, stdin string
	args        []string
}

func finishSafe(t *testing.T, file string, did func(kind string)) {
	data, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "book.xlsx")
	trials := "" // "none": as in a workbook too large for them
	budget := xlsx.TrialBytes
	run := func(stdin string, args ...string) (string, error) {
		var out, errs strings.Builder
		xlsx.TrialBytes = budget
		if trials == "none" {
			xlsx.TrialBytes = 0
		}
		if code := Main(args, strings.NewReader(stdin), &out, &errs); code != 0 {
			return out.String(), fmt.Errorf("sheets %s: %s", words.Join(args), errs.String())
		}
		return out.String(), nil
	}
	os.WriteFile(path, data, 0o644)
	wb, err := book.Open(path)
	if err != nil {
		return // one made to be refused
	}
	for _, e := range safeEdits(wb) {
		args := slices.Clone(e.args)
		for i, a := range args {
			if a == "@" {
				args[i] = path
			}
		}
		var said struct {
			Change struct {
				ToFinish []toFinish `json:"to_finish"`
			} `json:"change"`
		}
		tell := func(how string) []toFinish {
			t.Helper()
			os.WriteFile(path, data, 0o644)
			said.Change.ToFinish, trials = nil, how
			out, err := run(e.stdin, append([]string{"--json"}, args...)...)
			if err != nil || json.Unmarshal([]byte(out), &said) != nil {
				return nil // Excel would refuse it too, or sheets does not do it
			}
			return said.Change.ToFinish
		}
		// What is said of a workbook too large to try a command on comes first:
		// of the two, what it says otherwise is run too.
		lines := []toFinish{}
		if !strings.Contains(e.name, "(gaps)") {
			lines = tell("none")
		}
		for _, l := range tell("") {
			if !slices.ContainsFunc(lines, func(o toFinish) bool { return o.Command == l.Command }) {
				lines = append(lines, l)
			}
		}
		if len(lines) == 0 {
			continue
		}
		left, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		was := lookAt(t, path)
		for _, f := range lines {
			fail := func(format string, a ...any) {
				t.Errorf("%s: %s\n  to finish: %s: %s\n  %s", filepath.Base(file), e.name, f.What, strings.ReplaceAll(f.Command, path, "book.xlsx"), fmt.Sprintf(format, a...))
			}
			os.WriteFile(path, left, 0o644)
			var cmds [][]string
			broke := false
			for _, c := range strings.Split(f.Command, " && sheets ") {
				ws, err := words.Texts(strings.TrimPrefix(c, "sheets "))
				if err != nil {
					t.Fatal(err)
				}
				cmds = append(cmds, ws)
				if _, err := run("", ws...); err != nil {
					fail("%v", err)
					broke = true
					break
				}
			}
			if broke {
				continue
			}
			for _, c := range cmds {
				did(kindOf(c))
			}
			for _, d := range was.changed(lookAt(t, path), f, cmds) {
				fail("%s", d)
			}
		}
	}
}

// kindOf names a command by what it does.
func kindOf(c []string) string {
	k := c[0]
	for _, f := range []string{"--look", "--borders", "--rules", "--format", "--raw", "--title"} {
		if slices.Contains(c, f) {
			k += " " + f
		}
	}
	if k == "sheet" {
		k += " " + c[1]
	}
	return k
}

// safeEdits are the edits that leave things to finish, on every sheet.
func safeEdits(wb *grid.Workbook) []safeEdit {
	var out []safeEdit
	for _, s := range wb.Sheets {
		u := s.Used()
		if u.Empty() || u.Rows() < 3 || u.Rows() > 3000 || u.Cols() > 60 {
			continue
		}
		q := grid.QuoteSheet(s.Name) + "!"
		// back is a formula that reads cells of this sheet, for a new line that
		// reads it: a look-up, if there is one.
		back := ""
		for _, o := range wb.Sheets {
			o.Each(o.Used(), func(r, c int, x *grid.Cell) {
				reads := strings.Contains(x.Formula, ":") && (o == s || strings.Contains(x.Formula, s.Name+"!") || strings.Contains(x.Formula, q))
				if look := strings.Contains(x.Formula, "LOOKUP(") || strings.Contains(x.Formula, "MATCH("); reads && (back == "" || look) {
					back = grid.QuoteSheet(o.Name) + "!" + grid.CellName(r, c)
				}
			})
		}
		// text is a value like a cell's, for the same place dr and dc on.
		text := func(row, col, dr, dc int, how string) string {
			c := s.Get(row, col)
			f := wb.FormatOf(&c)
			date := f.Kind == grid.Date || f.Kind == grid.DateTime
			switch {
			case c.Formula != "":
				return "=" + formula.FromFile(formula.Shift(c.Formula, dr, dc))
			case how == "back" && c.Kind == grid.Number && back != "":
				return "=" + back + "+1"
			case how == "error" && c.Kind == grid.Number:
				return "=1/0"
			case how == "gaps" && col%2 == 0:
				return ""
			case c.Kind == grid.Number && date:
				return "2026-04-05"
			case c.Kind == grid.Number && how == "zeros":
				return strconv.FormatFloat(c.Num, 'f', 3, 64) + "0"
			case c.Kind == grid.Number:
				return strconv.FormatFloat(c.Num+1, 'f', -1, 64)
			case c.Kind == grid.Text && regexp.MustCompile(`^\d+(\.\d+)?$`).MatchString(c.Text):
				return "2.50"
			case c.Kind == grid.Text:
				return "New " + strings.Map(func(r rune) rune {
					if r < 32 || r == '"' {
						return -1
					}
					return r
				}, c.Text)
			case c.Kind == grid.Empty && how == "dates":
				return "2026-02-01"
			}
			return ""
		}
		line := func(row, c1, c2, dr int, how string) string {
			var cells []string
			for c := c1; c <= c2; c++ {
				cells = append(cells, text(row, c, dr, 0, how))
			}
			return strings.Join(cells, "\t") + "\n"
		}
		add := func(name, stdin string, args ...string) { out = append(out, safeEdit{name, stdin, args}) }
		cell := func(row, col int) string { return q + grid.CellName(row, col) }
		// Lists beside each other, each to its own last row.
		last := func(col int) int {
			r := u.R2
			for r >= u.R1 && func() bool { c := s.Get(r, col); return c.IsEmpty() && c.Formula == "" }() {
				r--
			}
			return r
		}
		for c1 := u.C1; c1 <= u.C2; c1++ {
			r, c2 := last(c1), c1
			for c2 < u.C2 && last(c2+1) == r {
				c2++
			}
			if r > u.R1+1 {
				for _, how := range []string{"", "error", "gaps", "zeros", "dates", "back"} {
					add("a row below row "+strconv.Itoa(r)+" ("+how+")", line(r, c1, c2, 1, how), "write", "@", "--from", "tsv", cell(r+1, c1))
				}
			}
			c1 = c2
		}
		add("a row below, whole", line(u.R2, u.C1, u.C2, 1, ""), "write", "@", "--from", "tsv", cell(u.R2+1, u.C1))
		add("two rows below", line(u.R2, u.C1, u.C2, 1, "")+line(u.R2, u.C1, u.C2, 2, "zeros"), "write", "@", "--from", "tsv", cell(u.R2+1, u.C1))
		for _, how := range []string{"", "gaps"} {
			// The total again, a row lower.
			total := strings.TrimSuffix(line(u.R2, u.C1, u.C2, 1, ""), "\n")
			for c := u.C1; c <= u.C2; c++ {
				if x := s.Get(u.R2, c); x.Kind == grid.Text && x.Formula == "" {
					total = strings.Replace(total, text(u.R2, c, 1, 0, ""), x.Text, 1)
				}
			}
			total = regexp.MustCompile(`([A-Z])\$?(\d+):([A-Z]+)\$?(\d+)`).ReplaceAllStringFunc(total, func(r string) string {
				if x, err := grid.ParseRange(strings.ReplaceAll(r, "$", "")); err == nil && x.R1 > 1 {
					x.R1--
					return x.String()
				}
				return r
			})
			add("over the last row ("+how+")", line(u.R2-1, u.C1, u.C2, 1, how)+total+"\n", "write", "@", "--from", "tsv", cell(u.R2, u.C1))
		}
		for _, r := range []int{u.R1 + 1, u.R1 + 2, u.R2, u.R2 + 1} {
			add(fmt.Sprintf("row %d put in", r), "", "rows", "insert", "@", q+strconv.Itoa(r))
			add(fmt.Sprintf("row %d put in and filled", r), "rows insert "+words.Quote(q+strconv.Itoa(r))+"\nwrite "+words.Quote(cell(r, u.C1))+" --from tsv <<END\n"+line(max(r-1, u.R1+1), u.C1, u.C2, 1, "")+"END\n", "do", "@")
		}
		add("a column put in", "", "cols", "insert", "@", q+grid.ColName(u.C2))
		var side strings.Builder
		for r := u.R1; r <= u.R2; r++ {
			side.WriteString(text(r, u.C2, 0, 1, "") + "\n")
		}
		add("a column beside", side.String(), "write", "@", "--from", "tsv", cell(u.R1, u.C2+1))
		// A filter left behind by a value typed in a row it shows.
		if x := s.Get(u.R1+1, u.C1); x.Kind != grid.Empty && x.Kind != grid.Error {
			for _, target := range append([]string{grid.FormatRef(s.Name, u)}, safeTables(s)...) {
				add("filtered, and a value typed over", "filter "+words.Quote(target)+" "+words.Quote(grid.ColName(u.C1)+" not blank")+
					"\nset "+words.Quote(cell(u.R1+1, u.C1))+" ''\n", "do", "@")
			}
		}
		// A name in a chart's title corrected.
		for _, c := range s.Charts {
			s.Each(u, func(r, col int, x *grid.Cell) {
				if (r == u.R1 || col == u.C1) && x.Kind == grid.Text && x.Formula == "" && len(x.Text) > 3 && strings.Contains(c.Title, x.Text) {
					add("a name in the title of the chart at "+c.Anchor+" corrected", "", "set", "@", cell(r, col), x.Text[:len(x.Text)-1]+"a"+x.Text[len(x.Text)-1:])
				}
			})
		}
		add("copied", "", "sheet", "copy", "@", s.Name, "Copy of it")
	}
	return out
}

func safeTables(s *grid.Sheet) (out []string) {
	for _, t := range s.Tables {
		out = append(out, t.Name)
	}
	return out
}

// seen is all a workbook holds, for telling what a command did to it.
type seen struct {
	spilled map[string]bool      // cells a dynamic array fills, by Sheet!A1
	cells   map[string]grid.Cell // by Sheet!A1
	codes   map[string]string    // number formats, of cells that hold something
	rules   map[string][]string  // what each cell's rules say, by Sheet!A1
	sheets  []string
	charts  map[string]string // by part: all but its ranges
	drawn   map[string]string // the look of a chart in the house style, which an edit draws anew
	refs    map[string][]string
	names   map[string]string
	rest    map[string]string // merges, widths, filters by sheet part; tables, notes
	looks   map[string]look   // by Sheet!A1, of every cell written in the file
	unknown int
}

var (
	safeRule    = regexp.MustCompile(`(?s)<(?:x14:)?(?:dataValidation|cfRule)\b[^>]*?(?:/>|>.*?</(?:x14:)?(?:dataValidation|cfRule)>)`)
	safeBlock   = regexp.MustCompile(`(?s)<((?:x14:)?(?:dataValidation|conditionalFormatting))\b[^>]*>.*?</(?:x14:)?(?:dataValidation|conditionalFormatting)>`)
	safeSqref   = regexp.MustCompile(`\ssqref="([^"]*)"|<xm:sqref>([^<]*)</xm:sqref>`)
	safeFormula = regexp.MustCompile(`(<(?:x14:)?formula[123]?>\s*(?:<xm:f>)?|<xm:f>)([^<]*)(</xm:f>\s*</x14:formula[123]?>|</xm:f>|</formula[123]?>)`)
	emptyF      = strings.NewReplacer("<f >|</>", "", "<formula1 ></>", "", "<formula2 ></>", "")
	safeID      = regexp.MustCompile(`\{[0-9A-Fa-f-]{36}\}`)
	safeHouse   = regexp.MustCompile(`(?s)\bname="sheets chart \d+[^>]*>(?:.*?)<(?:\w+:)?chart\b[^>]*\br:id="([^"]+)"`)
	safeChartF  = regexp.MustCompile(`<(?:\w+:)?f>([^<]*)</(?:\w+:)?f>`)
	safeCache   = regexp.MustCompile(`(?s)<((?:\w+:)?(?:num|str|multiLvlStr)Cache)>.*?</(?:\w+:)?(?:num|str|multiLvlStr)Cache>|<(?:\w+:)?(?:num|str|multiLvlStr)Cache/>`)
	safeDefined = regexp.MustCompile(`(?s)<definedName\b([^>]*)>([^<]*)</definedName>`)
	safeKeep    = regexp.MustCompile(`(?s)<mergeCells\b.*?</mergeCells>|<cols>.*?</cols>|<sheetView\b.*?</sheetViews>|<hyperlinks>.*?</hyperlinks>|<pageMargins[^>]*?/?>|<sheetPr\b[^>]*/>|<sheetPr\b.*?</sheetPr>`)
	safeFilter  = regexp.MustCompile(`(?s)<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>`)
)

// look is how a cell looks, but for its number format.
type look struct{ font, fill, border, align string }

var (
	safePrefix = regexp.MustCompile(`<(/?)\w+:`)
	safeCell   = regexp.MustCompile(`<(c|row|col)\s[^>]*>`)
	safeAlign  = regexp.MustCompile(`<alignment\b[^>]*>`)
	safeSide   = regexp.MustCompile(`<(?:left|right|top|bottom|diagonal) [^>]*>(?:<color [^>]*>)?`)
	safePlain  = regexp.MustCompile(`^(?:font|fill|family|scheme|charset|patternFill (?:patternType=none)?>|bgColor indexed=64)`)
	safePart   = regexp.MustCompile(`^xl/(tables|comments|threadedComments)`)
)

// styleParts lists what a part of the styles holds, each written one way.
func styleParts(styles []byte, list, el string) (out [][]byte) {
	in := regexp.MustCompile(`(?s)<` + list + `\b[^>]*>(.*?)</` + list + `>`).FindSubmatch(styles)
	if in == nil {
		return nil
	}
	return regexp.MustCompile(`(?s)<`+el+`(?:\s[^>]*)?/>|<`+el+`(?:\s[^>]*)?>.*?</`+el+`>`).FindAll(in[1], -1)
}

// looksIn reads how a sheet's cells look, straight from the file.
func looksIn(styles, sheet []byte, name string, out map[string]look) {
	styles, sheet = safePrefix.ReplaceAll(styles, []byte("<$1")), safePrefix.ReplaceAll(sheet, []byte("<$1"))
	one := func(list, el string) (as []string) {
		for _, b := range styleParts(styles, list, el) {
			var bits []string
			if el == "border" {
				for _, side := range safeSide.FindAllString(canon(b), -1) {
					if strings.Contains(side, "style=") && !strings.Contains(side, "style=none") {
						// A border of no colour, or the automatic one, is black.
						bits = append(bits, regexp.MustCompile(`<color (?:auto=1|rgb=FF000000)?>`).ReplaceAllString(side, ""))
					}
				}
			} else {
				for _, bit := range strings.Split(strings.ReplaceAll(canon(b), "</>", ""), "<") {
					bit = strings.ReplaceAll(bit, " val=1>", " >")
					if bit != "" && !safePlain.MatchString(bit) {
						bits = append(bits, bit)
					}
				}
			}
			sort.Strings(bits)
			as = append(as, strings.Join(bits, " "))
		}
		return as
	}
	fonts, fills, borders := one("fonts", "font"), one("fills", "fill"), one("borders", "border")
	var looks []look
	at := func(all []string, xf []byte, attr string) string {
		if i, _ := strconv.Atoi(attrIn(xf, attr)); i < len(all) {
			return all[i]
		}
		return ""
	}
	for _, xf := range styleParts(styles, "cellXfs", "xf") {
		looks = append(looks, look{at(fonts, xf, "fontId"), at(fills, xf, "fillId"), at(borders, xf, "borderId"), strings.TrimSuffix(canon(safeAlign.Find(xf)), "<alignment >")})
	}
	for _, m := range safeCell.FindAllSubmatch(sheet, -1) {
		if string(m[1]) != "c" {
			continue
		}
		row, col, ok := grid.ParseCell(attrIn(m[0], "r"))
		if i, _ := strconv.Atoi(attrIn(m[0], "s")); ok && i < len(looks) {
			out[name+"!"+grid.CellName(row, col)] = looks[i]
		}
	}
}

var safeTag = regexp.MustCompile(`<(?:\w+:)?(?:Relationship|sheet)\s[^>]*>`)

var safeCols = regexp.MustCompile(`<cols >(?:<col [^>]*></>)*</>`)
var safeEmpty = regexp.MustCompile(`<(?:outlinePr|pageSetUpPr|sheetPr) ></>`)

// canon writes XML one way: attributes in order, those that say the default
// left out, no empty element or space between.
func canon(b []byte) string {
	d := xml.NewDecoder(bytes.NewReader(b))
	d.Strict = false
	defaults := map[string]bool{"showDropDown=0": true, "allowBlank=0": true, "showInputMessage=0": true, "showErrorMessage=0": true,
		"errorStyle=stop": true, "operator=between": true, "stopIfTrue=0": true, "percent=0": true, "bottom=0": true, "hiddenButton=0": true,
		"tabSelected=0": true, "shapeId=0": true, "hidden=0": true, "imeMode=noControl": true, "type=none": true, "customWidth=1": true,
		"enableFormatConditionsCalculation=1": true, "published=1": true, "autoPageBreaks=1": true, "summaryBelow=1": true, "summaryRight=1": true}
	var out strings.Builder
	for {
		tok, err := d.RawToken()
		if err != nil {
			return safeEmpty.ReplaceAllString(safeEmpty.ReplaceAllString(strings.TrimSuffix(out.String(), "</>"), ""), "")
		}
		switch x := tok.(type) {
		case xml.StartElement:
			var as []string
			for _, a := range x.Attr {
				v := map[string]string{"true": "1", "false": "0"}[a.Value]
				if v == "" {
					v = a.Value
				}
				k := a.Name.Local + "=" + v
				if a.Name.Space != "xmlns" && a.Name.Local != "xmlns" && !defaults[k] && v != "" && !slices.Contains([]string{"priority", "uid", "dxfId", "id", "sqref"}, a.Name.Local) {
					as = append(as, k)
				}
			}
			sort.Strings(as)
			out.WriteString("<" + x.Name.Local + " " + strings.Join(as, " ") + ">")
		case xml.EndElement:
			out.WriteString("</>")
		case xml.CharData:
			out.WriteString(strings.TrimSpace(string(x)))
		}
	}
}

func attrIn(tag []byte, name string) string {
	if g := regexp.MustCompile(`\s` + name + `="([^"]*)"`).FindSubmatch(tag); g != nil {
		return html.UnescapeString(string(g[1]))
	}
	return ""
}

func lookAt(t *testing.T, path string) seen {
	t.Helper()
	wb, err := book.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	out := seen{spilled: map[string]bool{}, cells: map[string]grid.Cell{}, codes: map[string]string{}, rules: map[string][]string{}, charts: map[string]string{}, drawn: map[string]string{}, refs: map[string][]string{}, names: map[string]string{}, rest: map[string]string{}, looks: map[string]look{}}
	parts := map[string][]byte{}
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		parts[f.Name], _ = io.ReadAll(r)
		r.Close()
	}
	for _, s := range wb.Sheets {
		out.sheets = append(out.sheets, s.Name)
		for _, a := range s.Spills {
			for r := a.R1; r <= a.R2; r++ {
				for c := a.C1; c <= a.C2; c++ {
					out.spilled[s.Name+"!"+grid.CellName(r, c)] = true
				}
			}
		}
		s.Each(s.Used(), func(r, c int, x *grid.Cell) {
			if x.IsEmpty() && x.Formula == "" {
				return
			}
			at := s.Name + "!" + grid.CellName(r, c)
			v := wb.AsRead(s, r, c, x)
			v.Formula = x.Formula
			out.cells[at], out.codes[at] = v, wb.FormatOf(x).Code
			if out.codes[at] == "" {
				out.codes[at] = fmt.Sprint(wb.FormatOf(x).Kind)
			}
		})
	}
	where := map[string]string{}
	targets := map[string]string{}
	for _, m := range safeTag.FindAll(parts["xl/_rels/workbook.xml.rels"], -1) {
		targets[attrIn(m, "Id")] = "xl/" + strings.TrimPrefix(strings.TrimPrefix(attrIn(m, "Target"), "/"), "xl/")
	}
	for _, m := range safeTag.FindAll(parts["xl/workbook.xml"], -1) {
		if n := attrIn(m, "sheetId"); n != "" {
			where[attrIn(m, "name")] = targets[attrIn(m, "r:id")]
		}
	}
	for sheet, part := range where {
		b := parts[part]
		for _, el := range safeBlock.FindAll(b, -1) {
			var rs []grid.Range
			for _, m := range safeSqref.FindAllSubmatch(el, -1) {
				for _, f := range strings.Fields(string(m[1]) + " " + string(m[2])) {
					if r, err := grid.ParseRange(f); err == nil {
						r.R2, r.C2 = min(r.R2, r.R1+400), min(r.C2, r.C1+60)
						rs = append(rs, r)
					}
				}
			}
			if len(rs) == 0 {
				continue
			}
			r0, c0 := rs[0].R1, rs[0].C1
			for _, r := range rs {
				r0, c0 = min(r0, r.R1), min(c0, r.C1)
			}
			for _, rule := range safeRule.FindAll(el, -1) {
				says := safeSqref.ReplaceAll(safeID.ReplaceAll(rule, nil), nil)
				for _, r := range rs {
					for row := r.R1; row <= r.R2; row++ {
						for col := r.C1; col <= r.C2; col++ {
							at := sheet + "!" + grid.CellName(row, col)
							out.rules[at] = append(out.rules[at], emptyF.Replace(canon(safeFormula.ReplaceAllFunc(says, func(m []byte) []byte {
								g := safeFormula.FindSubmatch(m)
								return []byte("<f>|" + html.EscapeString(formula.Shift(html.UnescapeString(string(g[2])), row-r0, col-c0)) + "</f>")
							}))))
						}
					}
				}
			}
		}
		out.rest[part] = canon(bytes.Join(safeKeep.FindAll(b, -1), nil))
		looksIn(parts["xl/styles.xml"], b, sheet, out.looks)
		out.rest["filter "+sheet] = canon(safeFilter.Find(b))
	}
	for _, rs := range out.rules {
		sort.Strings(rs)
	}
	house := map[string]bool{} // the charts sheets draws
	for name, b := range parts {
		if !strings.HasPrefix(name, "xl/drawings/drawing") {
			continue
		}
		rels := parts["xl/drawings/_rels/"+name[strings.LastIndexByte(name, '/')+1:]+".rels"]
		for _, m := range safeHouse.FindAllSubmatch(b, -1) {
			if g := regexp.MustCompile(`<Relationship\b[^>]*\bId="` + string(m[1]) + `"[^>]*>`).Find(rels); g != nil {
				if to := regexp.MustCompile(`charts/chart\d*\.xml`).Find(g); to != nil {
					house["xl/"+string(to)] = true
				}
			}
		}
	}
	kept := map[string][]string{} // by kind: a save may name the parts anew
	for name, b := range parts {
		if g := safePart.FindStringSubmatch(name); g != nil {
			kept[g[1]] = append(kept[g[1]], canon(b))
		}
		if strings.HasPrefix(name, "xl/charts/chart") {
			for _, g := range safeChartF.FindAllSubmatch(b, -1) {
				out.refs[name] = append(out.refs[name], html.UnescapeString(string(g[1])))
			}
			if house[name] || xlsx.HouseDrawn(b) || bytes.Contains(b, []byte("!_sheets.chart")) {
				out.drawn[name] = regexp.MustCompile(`![$A-Z0-9:]+|points map\[[^\]]*\]`).ReplaceAllString(xlsx.ChartLook(b), "!")
			}
			out.charts[name] = canon(safeChartF.ReplaceAll(safeCache.ReplaceAll(b, nil), nil))
		}
	}
	for kind, all := range kept {
		sort.Strings(all)
		out.rest[kind] = strings.Join(all, "\n")
	}
	for _, g := range safeDefined.FindAllSubmatch(parts["xl/workbook.xml"], -1) {
		if !strings.Contains(string(g[1]), "_sheets") {
			out.names[canon([]byte("<n "+string(g[1])+"/>"))] = html.UnescapeString(string(g[2]))
		}
	}
	return out
}

// changed lists what differs that the line does not name.
func (was seen) changed(now seen, f toFinish, cmds [][]string) (out []string) {
	say := func(format string, a ...any) {
		if len(out) < 4 {
			out = append(out, fmt.Sprintf(format, a...))
		}
	}
	has := func(k string) bool {
		return slices.ContainsFunc(cmds, func(c []string) bool { return strings.HasPrefix(kindOf(c), k) })
	}
	// The cells a command writes, or gives a look or rules.
	on := func(at string, cmd string, i int) bool {
		sheet, cell, _ := cutLast(at)
		for _, c := range cmds {
			if c[0] != cmd {
				continue
			}
			for k := i; k < len(c); k++ {
				if c[0] == "set" && k%2 == 1 {
					continue // the value
				}
				if r, err := grid.ParseRef(c[k], nil); err == nil && r.Range != nil && strings.EqualFold(r.Sheet, sheet) {
					row, col, _ := grid.ParseCell(cell)
					if r.Range.Contains(row, col) {
						return true
					}
				}
				if c[0] != "set" {
					break
				}
			}
		}
		return false
	}
	for at, a := range was.cells {
		b, ok := now.cells[at]
		if !ok {
			say("%s is gone", at)
			continue
		}
		written := on(at, "set", 2)
		if b.Formula != a.Formula && !written {
			say("%s: =%s became =%s", at, a.Formula, b.Formula)
		}
		if b.Kind == grid.Error && a.Kind != grid.Error {
			say("%s: %s became %s", at, a.Text, b.Text)
		}
		if same := xlsx.SameResult(a, b); !same && !written && !(has("filter") && a.Formula != "") && (a.Formula == "" && !now.spilled[at] || !has("set") && !has("name")) {
			say("%s: %v became %v", at, a, b)
		}
		if x, y := was.codes[at], now.codes[at]; x != y && x != "General" && !on(at, "style", 2) && !strings.HasPrefix(x, fmt.Sprint(grid.General)) {
			say("%s: its number format %s became %s", at, x, y)
		}
	}
	for at := range now.cells {
		// A result follows a name that grew, and spills further.
		if _, ok := was.cells[at]; !ok && !(now.spilled[at] && (has("set") || has("name"))) {
			say("%s is new", at)
		}
	}
	for at, d := range was.unlike(now, cmds) {
		say("%s: %s", at, d)
	}
	redated := has("sheet redate")
	for at, a := range was.rules {
		b := now.rules[at]
		if slices.Equal(a, b) {
			continue
		}
		sheet, _, _ := cutLast(at)
		switch {
		case has("copy --rules") || has("copy --look --rules") || has("copy --borders --rules"):
			for _, r := range a {
				if !slices.Contains(b, r) {
					say("%s: its rule %s is gone (%s)", at, r, b)
				}
			}
		case redated && slices.ContainsFunc(cmds, func(c []string) bool { return strings.EqualFold(c[3], sheet) }):
			if len(a) != len(b) {
				say("%s: %d rules became %d", at, len(a), len(b))
			}
			for _, d := range outsideDays(f.What, a, b) {
				say("%s: %s", at, d)
			}
		case has("validate"):
			strip := func(rs []string) []string {
				var out []string
				for _, r := range rs {
					if strings.Contains(r, "type=list") {
						r = regexp.MustCompile(`\|[^<]*<`).ReplaceAllString(r, "|<")
					}
					out = append(out, r)
				}
				return out
			}
			if !slices.Equal(strip(a), strip(b)) {
				say("%s: its rule %s became %s", at, a, b)
			}
		default:
			say("%s: its rules %s became %s", at, a, b)
		}
	}
	for at, b := range now.rules {
		if _, ok := was.rules[at]; !ok && !on(at, "copy", 3) {
			say("%s has new rules %s", at, b)
		}
	}
	// A chart in the house style is drawn again where rows it reads are shown or hidden.
	for part, a := range was.charts {
		if b, ok := now.charts[part]; !ok {
			say("%s is gone", part)
		} else if a != b && (!has("chart") && !has("filter") || was.drawn[part] == "" || was.drawn[part] != now.drawn[part]) {
			say("%s: something but its ranges changed", part)
		}
		// What covers a colour (_sheets.chart1.focus) reads what the others do.
		read := func(refs []string) (out []string) {
			for _, r := range refs {
				if !strings.Contains(r, "!_sheets.chart") && !slices.Contains(out, r) {
					out = append(out, r)
				}
			}
			return out
		}
		ra, rb := was.refs[part], now.refs[part]
		if len(ra) != len(rb) {
			ra, rb = read(ra), read(rb)
		}
		if !slices.Equal(ra, rb) && (!has("chart") || len(ra) != len(rb)) {
			say("%s: it read %s and reads %s", part, ra, rb)
		}
		for _, r := range rb {
			if x, err := grid.ParseRef(r, nil); err == nil && x.Range != nil && !slices.ContainsFunc(now.sheets, func(s string) bool { return strings.EqualFold(s, x.Sheet) }) {
				if !slices.Contains(ra, r) {
					say("%s reads %s: no such sheet", part, r)
				}
			}
		}
	}
	for n, a := range was.names {
		if b, ok := now.names[n]; !ok {
			say("the name %s is gone", n)
		} else if a != b && !(has("name") && slices.ContainsFunc(cmds, func(c []string) bool {
			return strings.Contains(n, "name="+c[len(c)-1]) || len(c) > 3 && strings.Contains(n, "name="+c[3])
		})) &&
			!((has("view") || has("filter")) && strings.Contains(n, "_FilterDatabase")) {
			say("the name %s: %s became %s", n, a, b)
		}
	}
	for k, a := range was.rest {
		b := now.rest[k]
		if has("style") || has("copy --look") { // a column is widened for what it now shows
			a, b = safeCols.ReplaceAllString(a, ""), safeCols.ReplaceAllString(b, "")
		}
		if a != b && !((has("view") || has("filter")) && strings.HasPrefix(k, "filter ")) {
			i := 0
			for i < min(len(a), len(b)) && a[i] == b[i] {
				i++
			}
			say("%s: …%.300s became …%.300s", k, a[max(0, i-60):], b[max(0, i-60):])
		}
	}
	return out
}

// The guard sees a trendline lost from a chart someone made, though its look in
// words is the same: only a chart in the house style is drawn anew by an edit.
func TestFinishSafeSeesAnothersChart(t *testing.T) {
	path := filepath.Join(t.TempDir(), "book.xlsx")
	f := excelize.NewFile()
	f.SetSheetRow("Sheet1", "A1", &[]any{"", "Units"})
	for r := 2; r < 6; r++ {
		f.SetSheetRow("Sheet1", grid.CellName(r, 1), &[]any{r, r * r})
	}
	if err := f.AddChart("Sheet1", "D2", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$5", Values: "Sheet1!$B$2:$B$5"}}}); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	was := lookAt(t, path)
	rezip(t, path, func(name, part string) string {
		if strings.HasPrefix(name, "xl/charts/chart") {
			return regexp.MustCompile(`<(c:)?cat>`).ReplaceAllString(part, `<${1}trendline><${1}trendlineType val="linear"/></${1}trendline>$0`)
		}
		return part
	})
	cmd := [][]string{{"chart", "set", path, "Sheet1!D2", "--title", "Units"}}
	if got := was.changed(lookAt(t, path), toFinish{}, cmd); len(got) == 0 {
		t.Error("a part of a chart someone made is another, and it is not seen")
	}
}

// unlike finds the cells whose look a command changed and should not have:
// any but those it copies one to, which take the look (or the borders) of the
// cells it is copied from and no other.
func (was seen) unlike(now seen, cmds [][]string) map[string]string {
	out := map[string]string{}
	want := maps.Clone(was.looks)
	to := map[string]bool{}
	for _, c := range cmds {
		if c[0] != "copy" || !slices.Contains(c, "--look") && !slices.Contains(c, "--borders") {
			continue
		}
		src, err1 := grid.ParseRef(c[2], nil)
		dst, err2 := grid.ParseRef(c[3], nil)
		if err1 != nil || err2 != nil || src.Range == nil || dst.Range == nil {
			out[c[3]] = "its command is not one of cells"
			continue
		}
		s, d := *src.Range, *dst.Range
		for row := d.R1; row <= max(d.R2, d.R1+s.Rows()-1); row++ {
			for col := d.C1; col <= max(d.C2, d.C1+s.Cols()-1); col++ {
				from, ok := was.looks[src.Sheet+"!"+grid.CellName(s.R1+(row-d.R1)%s.Rows(), s.C1+(col-d.C1)%s.Cols())]
				at := dst.Sheet + "!" + grid.CellName(row, col)
				if to[at] = true; !ok {
					delete(want, at) // the row's or column's, not told here
					continue
				}
				if slices.Contains(c, "--borders") {
					own, ok := want[at]
					if !ok { // the row's or column's: only its borders are told
						own = now.looks[at]
					}
					own.border = from.border
					from = own
				}
				want[at] = from
			}
		}
	}
	for at, a := range want {
		if b, ok := now.looks[at]; ok && a != b {
			out[at] = fmt.Sprintf("it looks %q and should %q", b, a)
		} else if !ok && !to[at] {
			out[at] = "its look is gone"
		}
	}
	return out
}

func cutLast(at string) (sheet, cell string, ok bool) {
	i := strings.LastIndex(at, "!")
	return at[:i], at[i+1:], true
}

var safeDay = regexp.MustCompile(`DATE\((\d+),(\d+),(\d+)\)`)
var safeSpan = regexp.MustCompile(`: (\d{4}-\d\d-\d\d) to (\d{4}-\d\d-\d\d)`)

// outsideDays lists the rules that name days outside the time a line names,
// and moved all the same.
func outsideDays(what string, a, b []string) (out []string) {
	g := safeSpan.FindStringSubmatch(what)
	if g == nil {
		return []string{"the line names no time"}
	}
	for _, r := range a {
		if slices.Contains(b, r) {
			continue
		}
		for _, d := range safeDay.FindAllStringSubmatch(r, -1) {
			y, _ := strconv.Atoi(d[1])
			m, _ := strconv.Atoi(d[2])
			n, _ := strconv.Atoi(d[3])
			if day := fmt.Sprintf("%04d-%02d-%02d", y, m, n); day < g[1] || day > g[2] {
				// The day before for what comes after it, the day after for what
				// comes before.
				at := time.Date(y, time.Month(m), n, 0, 0, 0, 0, time.UTC)
				cf := strings.ReplaceAll(html.UnescapeString(r), "<f >|", "")
				after := strings.Contains(r, "operator=greaterThan ") || strings.Contains(cf, ">"+d[0])
				before := strings.Contains(r, "operator=lessThan ") || strings.Contains(cf, "<"+d[0]) && !strings.Contains(cf, "<="+d[0])
				if after && at.AddDate(0, 0, 1).Format("2006-01-02") == g[1] || before && at.AddDate(0, 0, -1).Format("2006-01-02") == g[2] {
					continue
				}
				out = append(out, "a rule of "+day+" moved: "+r)
			}
		}
	}
	return out
}
