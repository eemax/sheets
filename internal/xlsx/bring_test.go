package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"maps"
	"math"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

// targets are the workbooks every sheet is brought into: one like most, one of
// another theme, palette and default font, and one LibreOffice made.
func bringTargets(t testing.TB) map[string][]byte {
	read := func(name string) []byte {
		b, err := os.ReadFile(filepath.Join("testdata", name))
		if err != nil {
			t.Fatal(err)
		}
		return b
	}
	return map[string][]byte{"plain": read("kinds_xlsxwriter.xlsx"), "themed": otherLooks(t, read("tables.xlsx")), "office": read("sight/looks-libreoffice.xlsx")}
}

// otherLooks gives a workbook a theme with other colours and fonts, a palette
// and a default font of its own.
func otherLooks(t testing.TB, data []byte) []byte {
	t.Helper()
	p, err := openParts(data)
	if err != nil {
		t.Fatal(err)
	}
	theme := p.rel("/theme")
	raw, err := p.p.read(theme)
	if err != nil {
		t.Fatal(err)
	}
	n := 0
	raw = regexp.MustCompile(`(srgbClr val|lastClr)="[0-9A-Fa-f]{6}"`).ReplaceAllFunc(raw, func(m []byte) []byte {
		n++
		return fmt.Appendf(nil, `%s="%02X%02X%02X"`, m[:bytes.IndexByte(m, '=')], 20+n*17%200, 250-n*13%200, n*41%256)
	})
	raw = regexp.MustCompile(`<a:latin typeface="[^"]*"`).ReplaceAll(raw, []byte(`<a:latin typeface="Georgia"`))
	p.put(theme, raw)
	styles := p.rel("/styles")
	raw, _ = p.p.read(styles)
	s, err := readNode(raw)
	if err != nil {
		t.Fatal(err)
	}
	f := s.kid("fonts").kids[0]
	f.kids = []*node{el("sz", "val", "9"), el("color", "theme", "1"), el("name", "val", "Verdana"), el("family", "val", "2")}
	colors := el("indexedColors")
	for i := range 64 {
		colors.with(el("rgbColor", "rgb", fmt.Sprintf("00%02X%02X%02X", i*4, 255-i*3, i*2)))
	}
	at := slices.IndexFunc(s.kids, func(k *node) bool { return k.is("extLst") })
	if at < 0 {
		at = len(s.kids)
	}
	s.keep(func(k *node) bool { return !k.is("colors") })
	s.kids = slices.Insert(s.kids, min(at, len(s.kids)), el("colors").with(colors))
	p.put(styles, s.part())
	out, err := p.file()
	if err != nil {
		t.Fatal(err)
	}
	return out
}

func brought(t testing.TB, into []byte, from Other, sheet, to string) (data []byte, e *Editor, notes []string, err error) {
	t.Helper()
	if e, err = OpenEditorData("book.xlsx", into); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { e.Close() })
	if notes, err = e.BringSheet(from, sheet, to); err != nil {
		return nil, e, nil, err
	}
	if data, err = e.Render(); err != nil {
		t.Fatalf("saving: %v", err)
	}
	return data, e, notes, nil
}

func allBooks(t testing.TB) (files []string) {
	for _, g := range []string{"testdata/*.xlsx", "testdata/*/*.xlsx", "../fuzz/testdata/*/*.xlsx", "../cli/testdata/excel-edits/books/*.xlsx"} {
		m, err := filepath.Glob(g)
		if err != nil {
			t.Fatal(err)
		}
		files = append(files, m...)
	}
	return files
}

// TestBringEverySheet brings every sheet of every test workbook into three
// others: it has to look, and say, what it does at home. Of sheets with charts in
// the house style, one of a kind (oneOfAKind).
func TestBringEverySheet(t *testing.T) {
	targets := bringTargets(t)
	order := slices.Sorted(maps.Keys(targets))
	files := allBooks(t)
	for i, file := range files {
		if testwork.Sampling() || testwork.Whole() {
			if !testwork.Take(i, len(files)) && filepath.Base(file) != "aud_plain.xlsx" {
				continue
			}
		} else if raceSlow > 1 && i%16 != 0 {
			continue
		}
		t.Run(filepath.Base(file), func(t *testing.T) {
			t.Parallel()
			data, err := os.ReadFile(file)
			if err != nil {
				t.Fatal(err)
			}
			wb, _, _, err := parse(data)
			if err != nil {
				t.Skip(err)
			}
			was, err := Sights(data)
			if err != nil {
				t.Skip(err)
			}
			tried := oneOfAKind(t, data)
			_, _, sourceErr := Guard(nil, data)
			for _, s := range wb.Sheets {
				if was.Sheet(s.Name) == nil || !tried(s.Name) { // a chart sheet
					continue
				}
				for j, into := range order {
					target := targets[into]
					at := s.Name + " into " + into
					out, e, notes, err := brought(t, target, Other{Name: "other.xlsx", Data: data}, s.Name, "Brought here")
					if err != nil {
						t.Logf("%s: %v", at, err)
						continue
					}
					if os.Getenv("BRING_NOTES") != "" {
						for _, n := range notes {
							t.Logf("%s: %s", at, n)
						}
					}
					if sourceErr != nil {
						continue // Excel does not open where it comes from
					}
					if _, note, err := Guard(target, out); err != nil || note != "" {
						t.Errorf("%s: Excel would refuse it: %v %s", at, err, note)
					}
					now, err := Sights(out)
					if err != nil {
						t.Errorf("%s: %v", at, err)
						continue
					}
					there, _, _, err := parse(out)
					if err != nil {
						t.Errorf("%s: %v", at, err)
						continue
					}
					for _, d := range unlike(was, now, wb, there, s.Name, "Brought here", (i+j)%3 == 0) {
						t.Errorf("%s: %s", at, d)
					}
					for _, own := range e.Workbook().Sheets[:len(e.Workbook().Sheets)-1] {
						if there.Sheet(own.Name) == nil {
							t.Errorf("%s: %s is gone", at, own.Name)
						}
						if (i+j)%3 != 0 {
							continue
						}
						// Brought again, it adds no formats and no texts.
						if again, _, _, err := brought(t, out, Other{Name: "other.xlsx", Data: data}, s.Name, "Again"); err != nil {
							t.Errorf("%s: again: %v", at, err)
						} else if x, y := styleCounts(t, out), styleCounts(t, again); x != y {
							t.Errorf("%s: its formats were %s, and with a second copy are %s", at, x, y)
						}
					}
				}
			}
		})
	}
}

// styleCounts are how many formats of each kind a workbook has.
func styleCounts(t testing.TB, data []byte) string {
	p, err := openParts(data)
	if err != nil {
		t.Fatal(err)
	}
	s, err := p.p.styleSide()
	if err != nil {
		t.Fatal(err)
	}
	var out []string
	for _, list := range styleParts[:9] {
		out = append(out, fmt.Sprintf("%s %d", list, len(s.items(list))))
	}
	out = append(out, fmt.Sprintf("texts %d", func() int { _, _, items, _ := textsOf(p); return len(items) }()))
	return strings.Join(out, ", ")
}

// drawnOf is what a series draws, from cells or values of its own; ? for what
// is not known.
func drawnOf(wb *grid.Workbook, s SeriesSight) string {
	read := func(f string) string {
		if !plainRange.MatchString(f) {
			return strings.NewReplacer(`"`, "", "{", "", "}", "", "#N/A", "0").Replace(f)
		}
		r := formula.Refs(f)[0]
		on := wb.Sheet(r.Sheet)
		if on == nil {
			return "?"
		}
		var out []string
		for row := r.Range.R1; row <= r.Range.R2; row++ {
			for col := r.Range.C1; col <= r.Range.C2; col++ {
				switch c := wb.Value(on, row, col); {
				case c == nil:
					out = append(out, "")
				case c.Pending:
					out = append(out, "?")
				case c.Kind == grid.Number:
					out = append(out, strconv.FormatFloat(c.Num, 'g', -1, 64))
				default:
					out = append(out, c.Text)
				}
			}
		}
		return strings.Join(out, ",")
	}
	return s.Kind + "|" + read(s.Name) + "|" + read(s.Categories) + "|" + read(s.Values)
}

// unlike tells how a sheet looks and reads otherwise than the one it is a copy of.
// worked has its formulas worked out anew as well.
func unlike(a, b *Sight, wa, wb *grid.Workbook, from, to string, worked bool) (out []string) {
	say := func(what string, x, y any) {
		if len(out) < 12 {
			out = append(out, fmt.Sprintf("%s was %+v, is %+v", what, x, y))
		}
	}
	same := func(what string, x, y any) {
		if p, q := fmt.Sprintf("%+v", x), fmt.Sprintf("%+v", y); p != q {
			say(what, p, q)
		}
	}
	x, y := a.Sheet(from), b.Sheet(to)
	sx, sy := wa.Sheet(from), wb.Sheet(to)
	if y == nil || sy == nil {
		return []string{"it is not there"}
	}
	// Worked out anew, its formulas give what those there give.
	anew := func(wb *grid.Workbook) *grid.Workbook {
		n := wb.Copy()
		for _, s := range n.Sheets {
			s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
				if c.Formula != "" {
					c.Pending, c.Computed = true, false
				}
			})
		}
		n.Resolver = &calc{wb: n}
		return n
	}
	na, nb := wa, wb
	if worked {
		na, nb = anew(wa), anew(wb)
	}
	on := nb.Sheet(to)
	on.Each(on.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula == "" || wa.Date1904 != wb.Date1904 || strings.Contains(strings.ToUpper(c.Formula), "RAND") {
			return
		}
		u, v := na.Value(na.Sheet(from), row, col), nb.Value(on, row, col)
		if u != nil && !u.Pending && (v.Pending || !sameResult(valueOnly(*u), valueOnly(*v))) {
			// A value that stands for a formula is the one its file has.
			if w := wa.Value(sx, row, col); v.Pending || !sameResult(valueOnly(*w), valueOnly(*v)) {
				say(grid.CellName(row, col)+" worked out, ="+c.Formula, valueOnly(*u), valueOnly(*v))
			}
		}
	})
	same("state", x.State, y.State)
	same("tab", x.TabColor, y.TabColor)
	same("view", []any{x.GridLines, x.Headings, x.Zeros, x.Formulas, x.RightToLeft, x.Zoom, x.Freeze, x.Protected}, []any{y.GridLines, y.Headings, y.Zeros, y.Formulas, y.RightToLeft, y.Zoom, y.Freeze, y.Protected})
	same("merges", x.Merges, y.Merges)
	same("filter", x.Filter, y.Filter)
	same("groups", x.Outline, y.Outline)
	same("notes", x.Notes, y.Notes)
	same("drawn", x.Drawn, y.Drawn)
	same("default height", []any{x.DefaultHeight, x.RestHidden}, []any{y.DefaultHeight, y.RestHidden})

	used := x.cells.Used()
	r2, c2 := max(sx.Used().R2, used.R2)+2, max(sx.Used().C2, used.C2)+2
	digit := func(s *Sight) float64 { return max(digitWidth(s.Font, s.Size), 0) }
	size := func(s *SheetSight, c int) (float64, bool) {
		for _, z := range s.Cols {
			if c >= z.From && c <= z.To {
				return z.Width, z.Hidden
			}
		}
		return s.DefaultWidth, false
	}
	for c := 1; c <= c2; c++ {
		w, h := size(x, c)
		v, i := size(y, c)
		if digit(a) > 0 && digit(b) > 0 {
			w, v = w*digit(a), v*digit(b)
		}
		if math.Abs(w-v) > .6 || h != i {
			say(fmt.Sprintf("column %d's width", c), w, v)
		}
	}
	row := func(s *SheetSight, r int) RowSize {
		for _, z := range s.Rows {
			if r >= z.From && r <= z.To {
				return RowSize{Height: z.Height, Hidden: z.Hidden, Fitted: z.Fitted}
			}
		}
		return RowSize{}
	}
	for r := 1; r <= r2; r++ {
		same(fmt.Sprintf("row %d", r), row(x, r), row(y, r))
	}
	for r := 1; r <= min(r2, 400); r++ {
		for c := 1; c <= min(c2, 60); c++ {
			at := grid.CellName(r, c)
			p, q := a.LookAt(from, r, c), b.LookAt(to, r, c)
			if p != q {
				say(at+"'s look", p, q)
			}
			u, v := wa.Value(sx, r, c), wb.Value(sy, r, c)
			if u == nil {
				u = &grid.Cell{}
			}
			if v == nil {
				v = &grid.Cell{}
			}
			if k := wa.FormatOf(u).Kind; wa.Date1904 != wb.Date1904 && u.Kind == grid.Number && (k == grid.Date || k == grid.DateTime) {
				moved := *u
				moved.Num += map[bool]float64{true: 1462, false: -1462}[wa.Date1904]
				u = &moved
			}
			switch {
			case u.Pending && v.Kind == grid.Error && v.Text == "#N/A":
			case u.Pending != v.Pending:
				say(at+" known", !u.Pending, !v.Pending)
			case !u.Pending && !sameResult(valueOnly(*u), valueOnly(*v)):
				say(at, valueOnly(*u), valueOnly(*v))
			}
			if fu, fv := u.Formula, v.Formula; fv != "" && formula.RenameSheet(fv, to, from) != fu && len(sx.Tables) == 0 {
				say(at+"'s formula", fu, fv)
			}
		}
	}
	if len(x.Links) < len(y.Links) || len(x.Validations) < len(y.Validations) || len(x.Conditionals) < len(y.Conditionals) || len(x.Charts) != len(y.Charts) || len(x.Tables) != len(y.Tables) {
		say("links, validations, rules, charts, tables", []int{len(x.Links), len(x.Validations), len(x.Conditionals), len(x.Charts), len(x.Tables)},
			[]int{len(y.Links), len(y.Validations), len(y.Conditionals), len(y.Charts), len(y.Tables)})
	}
	for i := range min(len(x.Charts), len(y.Charts)) {
		p, q := x.Charts[i], y.Charts[i]
		same("chart place", p.Place, q.Place)
		same("chart", []any{p.Type, p.Title, p.Legend, p.ValueFormat, p.Reversed, p.CrossesMax, len(p.Series)}, []any{q.Type, q.Title, q.Legend, q.ValueFormat, q.Reversed, q.CrossesMax, len(q.Series)})
		for j := range min(len(p.Series), len(q.Series)) {
			u, v := drawnOf(wa, p.Series[j]), drawnOf(wb, q.Series[j])
			if u != v && !strings.Contains(u, "?") && !strings.Contains(u, "[0]!") {
				say("series", u, v)
			}
			color := func(s *Sight, c string) string {
				if c == "" && j < len(s.Accents) && !strings.Contains(p.Type, "pie") {
					return s.Accents[j]
				}
				return c
			}
			if m, n := color(a, p.Series[j].Color), color(b, q.Series[j].Color); m != n && len(p.Series[j].PointColors) == 0 && len(q.Series[j].PointColors) == 0 {
				say("series colour", m, n)
			}
		}
	}
	for i := range min(len(x.Tables), len(y.Tables)) {
		same("table", []any{x.Tables[i].Range, x.Tables[i].Columns}, []any{y.Tables[i].Range, y.Tables[i].Columns})
	}
	return out
}

func fixtureBook(t testing.TB, name string) []byte {
	t.Helper()
	b, err := os.ReadFile(filepath.Join("testdata", name))
	if err != nil {
		t.Fatal(err)
	}
	return b
}

func partsLike(t testing.TB, data []byte, match string) string {
	t.Helper()
	p, err := openParts(data)
	if err != nil {
		t.Fatal(err)
	}
	var out strings.Builder
	for _, zp := range p.list {
		if regexp.MustCompile(match).MatchString(zp.name) {
			out.Write(zp.data)
		}
	}
	return html.UnescapeString(out.String())
}

// TestBringReads holds what reads the sheet there, or another, to what it reads
// here.
func TestBringReads(t *testing.T) {
	for _, name := range []string{"bring/stock_xlsxwriter.xlsx", "bring/stock_libreoffice.xlsx"} {
		t.Run(name, func(t *testing.T) {
			data, _, _, err := brought(t, bringTargets(t)["themed"], Other{Name: "prices.xlsx", Data: fixtureBook(t, name)}, "Stock", "New stock")
			if err != nil {
				t.Fatal(err)
			}
			wb, err := ReadBytes(data)
			if err != nil {
				t.Fatal(err)
			}
			s := wb.Sheet("New stock")
			sheet := partsLike(t, data, fmt.Sprintf(`^xl/worksheets/sheet%d\.xml$`, len(wb.Sheets)))
			for _, want := range []string{"$C4>0.25*100", "$B4>100", `"Low,Mid,High"`, "<formula1>0.05</formula1>", `location="'New stock'!A3"`, "'New stock'!B4:C4"} {
				if !strings.Contains(sheet, want) {
					t.Errorf("no %s", want)
				}
			}
			if strings.Contains(sheet, "Rates") {
				t.Errorf("it still names Rates: %s", regexp.MustCompile(`.{40}Rates.{20}`).FindString(sheet))
			}
			drawn := partsLike(t, data, `^xl/(drawings|charts)/[^/]*\.xml$`)
			for _, want := range []string{"New stock", "4F81BD"} {
				if !strings.Contains(drawn, want) {
					t.Errorf("no %s in what is drawn", want)
				}
			}
			if m := regexp.MustCompile(`(?:f>|textlink=")'?(?:Rates|Stock)'?!.{8}`).FindString(drawn); m != "" {
				t.Errorf("what is drawn reads %s", m)
			}
			names := partsLike(t, data, `^xl/workbook\.xml$`)
			for _, want := range []string{"'New stock'!$B$4:$B$8", "'New stock'!$A$1:$H$18", "'New stock'!$1:$3"} {
				if !strings.Contains(names, want) {
					t.Errorf("no name for %s", want)
				}
			}
			if strings.Contains(names, "Rates") {
				t.Error("a name reads Rates")
			}
			if c := s.At(11, 4); c == nil || c.Formula != "" || c.Num != 701.25 {
				t.Errorf("D11 is %+v", c)
			}
		})
	}
}

// TestBringCharts: a chart of what stays behind keeps what it drew.
func TestBringCharts(t *testing.T) {
	data, _, _, err := brought(t, fixtureBook(t, "museum.xlsx"), Other{Name: "p.xlsx", Data: fixtureBook(t, "bring/stock_xlsxwriter.xlsx")}, "Stock", "")
	if err != nil {
		t.Fatal(err)
	}
	sight, err := Sights(data)
	if err != nil {
		t.Fatal(err)
	}
	c := sight.Sheet("Stock").Charts[1].Series[0]
	if c.Name != `"Rate"` || c.Categories != `{"Low","Mid","High"}` || c.Values != "{0.05,0.1,0.25}" {
		t.Errorf("the pie draws %+v", c)
	}
}

// TestBringDates: between a workbook that counts days from 1900 and one from
// 1904, days stay the days they are.
func TestBringDates(t *testing.T) {
	from1904, plain := fixtureBook(t, "against_1904.xlsx"), fixtureBook(t, "museum.xlsx")
	wb, err := ReadBytes(from1904)
	if err != nil {
		t.Fatal(err)
	}
	if !wb.Date1904 {
		t.Fatal("it counts from 1900")
	}
	shown := func(wb *grid.Workbook, sheet string) (out []string) {
		s := wb.Sheet(sheet)
		s.Each(s.Used(), func(row, col int, _ *grid.Cell) {
			c := wb.Value(s, row, col)
			out = append(out, grid.CellName(row, col)+" "+grid.Display(c, wb.FormatOf(c), wb.Date1904))
		})
		return out
	}
	name := wb.Sheets[0].Name
	there, _, _, err := brought(t, plain, Other{Name: "mac.xlsx", Data: from1904}, name, "Mac")
	if err != nil {
		t.Fatal(err)
	}
	now, _ := ReadBytes(there)
	if a, b := shown(wb, name), shown(now, "Mac"); !slices.Equal(a, b) {
		t.Errorf("it showed %v, and shows %v", a, b)
	}
	// And back.
	back, _, _, err := brought(t, from1904, Other{Name: "book.xlsx", Data: there}, "Mac", "Back")
	if err != nil {
		t.Fatal(err)
	}
	if now, _ = ReadBytes(back); !slices.Equal(shown(wb, name), shown(now, "Back")) {
		t.Errorf("back again it shows %v", shown(now, "Back"))
	}
	// A formula with a day in it as a number would show another.
	if _, _, _, err = brought(t, plain, Other{Name: "mac.xlsx", Data: fixtureBook(t, "dates1904.xlsx")}, "S", ""); err == nil || !strings.Contains(err.Error(), "count days from different years") {
		t.Errorf("a formula that tells the years apart: %v", err)
	}
}

// TestBringThreads: threads brought twice are not one thread, and their people
// come once.
func TestBringThreads(t *testing.T) {
	from := Other{Name: "threads.xlsx", Data: fixtureBook(t, "threads.xlsx")}
	wb, err := ReadBytes(from.Data)
	if err != nil {
		t.Fatal(err)
	}
	i := slices.IndexFunc(wb.Sheets, func(s *grid.Sheet) bool { return len(s.Notes) > 0 })
	name := wb.Sheets[i].Name
	one, _, _, err := brought(t, fixtureBook(t, "museum.xlsx"), from, name, "One")
	if err != nil {
		t.Fatal(err)
	}
	two, _, _, err := brought(t, one, from, name, "Two")
	if err != nil {
		t.Fatal(err)
	}
	now, err := ReadBytes(two)
	if err != nil {
		t.Fatal(err)
	}
	for _, s := range []string{"One", "Two"} {
		if a, b := fmt.Sprint(wb.Sheets[i].Notes), fmt.Sprint(now.Sheet(s).Notes); a != b {
			t.Errorf("the notes on %s: %s, not %s", s, b, a)
		}
	}
	ids := map[string]int{}
	for _, m := range regexp.MustCompile(` id="(\{[^"]*\})"`).FindAllStringSubmatch(partsLike(t, two, `threadedComment\d+\.xml$`), -1) {
		ids[m[1]]++
	}
	if len(ids) < 2 {
		t.Fatalf("%d comments", len(ids))
	}
	for id, n := range ids {
		if n > 1 {
			t.Errorf("%s is there %d times", id, n)
		}
	}
	if a, b := strings.Count(partsLike(t, one, "persons/"), "<person "), strings.Count(partsLike(t, two, "persons/"), "<person "); a == 0 || a != b {
		t.Errorf("%d people, and with a second copy %d", a, b)
	}
}

// TestBringLeaves: what does not come is said, and nothing here points to it.
func TestBringLeaves(t *testing.T) {
	p, err := openParts(fixtureBook(t, "bring/stock_xlsxwriter.xlsx"))
	if err != nil {
		t.Fatal(err)
	}
	drawing, _ := p.p.read("xl/drawings/drawing1.xml")
	with := bytes.Replace(drawing, []byte(`macro=""`), []byte(`macro="[0]!Count"`), 1)
	if bytes.Equal(with, drawing) {
		t.Fatal("no shape to give a macro")
	}
	p.put("xl/drawings/drawing1.xml", with)
	p.put("xl/custom/thing1.bin", []byte("x"))
	p.addRel("xl/worksheets/sheet2.xml", docRelNS+"/customProperty", "../custom/thing1.bin")
	p.put("xl/embeddings/doc1.bin", []byte("x"))
	p.addRel("xl/worksheets/sheet2.xml", docRelNS+"/oleObject", "../embeddings/doc1.bin")
	data, err := p.file()
	if err != nil {
		t.Fatal(err)
	}
	out, _, notes, err := brought(t, fixtureBook(t, "museum.xlsx"), Other{Name: "p.xlsx", Data: data}, "Stock", "")
	if err != nil {
		t.Fatal(err)
	}
	said := strings.Join(notes, "\n")
	for _, want := range []string{"what ran a macro there (a button, a shape) runs none here", "1 other part on Stock is not brought: sheets does not know what it is", "1 embedded object on Stock is not brought: sheets cannot carry it"} {
		if !strings.Contains(said, want) {
			t.Errorf("it does not say %q: %s", want, said)
		}
	}
	if s := partsLike(t, out, `\.rels$|drawing1\.xml$`); strings.Contains(s, "thing1") || strings.Contains(s, "doc1.bin") || strings.Contains(s, "Count") {
		t.Error("it points to what did not come")
	}
}
