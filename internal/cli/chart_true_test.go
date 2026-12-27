package cli

import (
	"archive/zip"
	"bytes"
	"fmt"
	"html"
	"io"
	"maps"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

// What a chart shows has to stay true: the colour on the bar it was given to,
// and a line where the figures under a title somebody wrote are others.

// sheetsRun runs a command of this build with one of the two editors.
func sheetsRun(t *testing.T, editor, stdin string, args ...string) string {
	t.Helper()
	var out, errs bytes.Buffer
	cmd := exec.Command(os.Args[0], args...)
	cmd.Env = append(os.Environ(), "SHEETS_TEST_MAIN=1", "SHEETS_UNDO=off", "SHEETS_STREAM="+editor, "GORACE=atexit_sleep_ms=0")
	cmd.Stdin, cmd.Stdout, cmd.Stderr = strings.NewReader(stdin), &out, &errs
	if err := cmd.Run(); err != nil {
		t.Fatalf("sheets %s: %v\n%s%s", strings.Join(args, " "), err, out.String(), errs.String())
	}
	return out.String()
}

// sheetsRefuse runs a command that may be refused.
func sheetsRefuse(editor string, args ...string) (string, error) {
	cmd := exec.Command(os.Args[0], args...)
	cmd.Env = append(os.Environ(), "SHEETS_TEST_MAIN=1", "SHEETS_UNDO=off", "SHEETS_STREAM="+editor, "GORACE=atexit_sleep_ms=0")
	out, err := cmd.CombinedOutput()
	return string(out), err
}

// rezip writes a workbook again with its parts changed.
func rezip(t *testing.T, path string, change func(name, part string) string) {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	r, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, f := range r.File {
		in, _ := f.Open()
		b, _ := io.ReadAll(in)
		in.Close()
		to, _ := w.Create(f.Name)
		io.WriteString(to, change(f.Name, string(b)))
	}
	w.Close()
	os.WriteFile(path, out.Bytes(), 0o644)
}

var (
	trueRef   = regexp.MustCompile(`<c:cat>.*?<c:f>([^<]*)</c:f>`)
	truePoint = regexp.MustCompile(`<c:dPt><c:idx val="(\d+)"/>.*?</c:dPt>`)
	trueName  = regexp.MustCompile(`<c:f>([^<]*)!(_sheets\.chart\d+\.focus)</c:f>`)
	trueIs    = regexp.MustCompile(`INDEX\([^,]*,(\d+)\)=\s*"([^"]*)"`)
)

// coloured reads, on its own and not through sheets' reader, the name of the
// bar with the colour in the one chart over a sheet's cells: "" for none. It
// also holds the hidden name to that bar.
func coloured(t *testing.T, path, sheet string) string {
	t.Helper()
	name, _ := colouredBar(t, path, sheet)
	return name
}

// colouredBar is the same with the bar's figure, which tells it from others of
// its name.
func colouredBar(t *testing.T, path, sheet string) (string, float64) {
	t.Helper()
	wb, err := book.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	parts := map[string]string{}
	rezip(t, path, func(name, part string) string { parts[name] = part; return part })
	found, figure, charts := "", 0.0, 0
	for name, part := range parts {
		g := trueRef.FindStringSubmatch(part)
		if !strings.HasPrefix(name, "xl/charts/chart") || g == nil {
			continue
		}
		ref, err := grid.ParseRef(html.UnescapeString(g[1]), nil)
		if err != nil || !strings.EqualFold(ref.Sheet, sheet) {
			continue
		}
		charts++
		at := func(i int) string {
			c := wb.Sheet(sheet).Get(ref.Range.R1+i, ref.Range.C1)
			return c.Text
		}
		ser, _, _ := strings.Cut(part, "_sheets.chart") // the cover has a grey one of its own
		n := 0
		for _, p := range truePoint.FindAllStringSubmatch(ser, -1) {
			if strings.Contains(p[0], `"1F5FA8"`) {
				i, _ := strconv.Atoi(p[1])
				found, figure = at(i), wb.Sheet(sheet).Get(ref.Range.R1+i, ref.Range.C1+1).Num
				n++
			}
		}
		if n > 1 {
			t.Errorf("%s: %d bars have the colour", sheet, n)
		}
		c := trueName.FindStringSubmatch(part)
		if strings.Contains(part, "pieChart") && c == nil && !strings.Contains(strings.Join(truePoint.FindAllString(ser, -1), ""), `val="tx1"`) {
			found, figure, n = "", 0, 0 // a pie where nothing stands out has its own shades
		}
		if n == 0 {
			if c != nil && !regexp.MustCompile(`name="`+regexp.QuoteMeta(c[2])+`"[^>]*>ROW\([^<]*\)\*0<`).MatchString(parts["xl/workbook.xml"]) {
				t.Errorf("%s: no bar has the colour, and the hidden name is still read", sheet)
			}
			continue
		}
		if c == nil {
			t.Fatalf("%s: nothing covers the coloured bar", sheet)
		}
		def := regexp.MustCompile(`name="` + regexp.QuoteMeta(c[2]) + `"[^>]*>([^<]*)<`).FindStringSubmatch(parts["xl/workbook.xml"])
		if def == nil {
			t.Fatalf("%s: the chart reads %s, which is not there", sheet, c[2])
		}
		is := trueIs.FindStringSubmatch(html.UnescapeString(def[1]))
		if is == nil {
			t.Fatalf("%s: the hidden name is %s", sheet, def[1])
		}
		if i, _ := strconv.Atoi(is[1]); is[2] != found || at(i-1) != found {
			t.Errorf("%s: %s has the colour, and the hidden name is for %s, row %s (%s)", sheet, found, is[2], is[1], at(i-1))
		}
	}
	if charts != 1 {
		t.Fatalf("%d charts read %s", charts, sheet)
	}
	return found, figure
}

func TestColourStaysOnItsBar(t *testing.T) {
	customers := []string{"Nordfjäll", "Havsvik", "Bergdal", "Solvik"}
	const table = "Kund,Utfall,Budget\nNordfjäll,6100,5200\nHavsvik,4100,4700\nBergdal,4000,3800\nSolvik,2300,3000\n"
	kinds := map[string][]string{"column": nil, "bar": {"--type", "bar"}, "plan": {"--against", "Budget"}, "pie": {"--type", "pie"}}
	unname := func(name, part string) string {
		if name == "xl/workbook.xml" {
			return regexp.MustCompile(`<definedNames>.*?</definedNames>`).ReplaceAllString(part, "")
		}
		return part
	}
	bleach := func(name, part string) string {
		if strings.HasPrefix(name, "xl/charts/chart") {
			return strings.ReplaceAll(part, `<a:srgbClr val="1F5FA8"/>`, `<a:srgbClr val="BFBFBF"/>`)
		}
		return part
	}
	restyle := func(name, part string) string {
		if strings.HasPrefix(name, "xl/charts/chart") {
			return strings.ReplaceAll(part, `sz="1400"`, `sz="1800"`)
		}
		return part
	}
	type step struct {
		stdin string
		args  []string
	}
	cmd := func(args ...string) step { return step{args: args} }
	cases := []struct {
		name  string
		spoil []func(name, part string) string // done to the file first
		steps []step
		on    []string // the sheets looked at after
		want  func(focus string) string
	}{
		{name: "two names corrected", steps: []step{cmd("set", "@", "@Nordfjäll", "Nordfjäll AB", "@focus", "@focus AB")}, on: []string{"Data"}, want: func(f string) string { return f + " AB" }},
		{name: "names corrected and sorted at once", steps: []step{{"set @Nordfjäll 'Nordfjäll AB' @focus '@focus AB'\nsort Data Utfall\n", []string{"do", "@"}}}, on: []string{"Data"}, want: func(f string) string { return f + " AB" }},
		{name: "copy", steps: []step{cmd("sheet", "copy", "@", "Data", "Kopia")}, on: []string{"Data", "Kopia"}},
		{name: "copy of a copy", steps: []step{cmd("sheet", "copy", "@", "Data", "K2"), cmd("sheet", "copy", "@", "K2", "Kopia")}, on: []string{"Data", "K2", "Kopia"}},
		{name: "copy, then the copy sorted", steps: []step{cmd("sheet", "copy", "@", "Data", "Kopia"), cmd("sort", "@", "Kopia", "Utfall")}, on: []string{"Data", "Kopia"}},
		{name: "copy and sort at once", steps: []step{{"sheet copy Data Kopia\nsort Kopia Utfall\n", []string{"do", "@"}}}, on: []string{"Data", "Kopia"}},
		{name: "sort and copy at once", steps: []step{{"sort Data Utfall\nsheet copy Data Kopia\nsort Data Kund\n", []string{"do", "@"}}}, on: []string{"Data", "Kopia"}},
		{name: "sort", steps: []step{cmd("sort", "@", "Data", "Kund")}, on: []string{"Data"}},
		{name: "sort, smallest first", steps: []step{cmd("sort", "@", "Data", "Utfall")}, on: []string{"Data"}},
		{name: "row inserted above", steps: []step{{"rows insert Data!2\nset Data!A2 Ny Data!B2 900 Data!C2 800\n", []string{"do", "@"}}}, on: []string{"Data"}},
		{name: "row inserted below the first", steps: []step{{"rows insert Data!3\nset Data!A3 Ny Data!B3 900 Data!C3 800\n", []string{"do", "@"}}}, on: []string{"Data"}},
		{name: "name lost, a cell set", spoil: []func(string, string) string{unname}, steps: []step{cmd("set", "@", "Data!F40", "1")}, on: []string{"Data"}},
		{name: "name lost, sort", spoil: []func(string, string) string{unname}, steps: []step{cmd("sort", "@", "Data", "Kund")}, on: []string{"Data"}},
		{name: "name lost, copy", spoil: []func(string, string) string{unname}, steps: []step{cmd("sheet", "copy", "@", "Data", "Kopia")}, on: []string{"Data", "Kopia"}},
		{name: "name lost, row inserted", spoil: []func(string, string) string{unname}, steps: []step{{"rows insert Data!2\nset Data!A2 Ny Data!B2 900 Data!C2 800\n", []string{"do", "@"}}}, on: []string{"Data"}},
		{name: "restyled, copy and sort at once", spoil: []func(string, string) string{restyle}, steps: []step{{"sheet copy Data Kopia\nsort Kopia Utfall\n", []string{"do", "@"}}}, on: []string{"Data", "Kopia"}},
		{name: "restyled, sort", spoil: []func(string, string) string{restyle}, steps: []step{cmd("sort", "@", "Data", "Kund")}, on: []string{"Data"}},
		{name: "restyled, name lost, sort", spoil: []func(string, string) string{restyle, unname}, steps: []step{cmd("sort", "@", "Data", "Kund")}, on: []string{"Data"}},
		{name: "restyled, copy", spoil: []func(string, string) string{restyle}, steps: []step{cmd("sheet", "copy", "@", "Data", "Kopia")}, on: []string{"Data", "Kopia"}},
		{name: "name and colour lost", spoil: []func(string, string) string{unname, bleach}, steps: []step{cmd("sheet", "copy", "@", "Data", "Kopia")}, on: []string{"Data", "Kopia"}, want: func(string) string { return "" }},
	}
	n := 0
	for _, kind := range slices.Sorted(maps.Keys(kinds)) {
		flags := kinds[kind]
		for _, editor := range []string{"never", "always"} {
			for _, focus := range []string{customers[1], customers[3]} { // in the middle, and last
				for i := range 2 * len(cases) {
					c, twin := cases[i/2], i%2 == 1
					// The race detector looks for races, not answers: some of each will do.
					n++
					if testwork.Sampling() {
						if !testwork.Take(n-1, len(kinds)*8*len(cases)) {
							continue
						}
					} else if raceSlow > 1 && !testwork.Whole() && n%22 != 0 {
						continue
					}
					t.Run(fmt.Sprintf("%s/%s/%s/%s/twin=%v", kind, editor, focus, c.name, twin), func(t *testing.T) {
						t.Parallel()
						path := filepath.Join(t.TempDir(), "book.xlsx")
						sheetsRun(t, editor, table, "write", path, "Data", "--from", "csv")
						sheetsRun(t, editor, "", append([]string{"chart", "add", path, "Data", "--y", "Utfall", "--title", focus + " kom inte upp i budget"}, flags...)...)
						// Another row of the same name, above it, and drawn first.
						at := map[string]int{customers[0]: 2, customers[1]: 3, customers[3]: 5}
						if twin {
							sheetsRun(t, editor, fmt.Sprintf("rows insert Data!3\nset Data!A3 %s Data!B3 900 Data!C3 800\n", focus), "do", path)
							at[customers[1]], at[customers[3]] = 4, 6
						}
						fill := func(s string) string {
							s = strings.ReplaceAll(s, "@focus AB", focus+" AB")
							s = strings.ReplaceAll(s, "@focus", fmt.Sprintf("Data!A%d", at[focus]))
							return strings.ReplaceAll(s, "@Nordfjäll", "Data!A2")
						}
						for _, f := range c.spoil {
							rezip(t, path, f)
						}
						said := ""
						for _, s := range c.steps {
							args := slices.Clone(s.args)
							for i := range args {
								if args[i] == "@" {
									args[i] = path
								}
								args[i] = fill(args[i])
							}
							said = sheetsRun(t, editor, fill(s.stdin), args...)
						}
						figure := map[string]float64{customers[1]: 4100, customers[3]: 2300}[focus]
						want := focus
						if c.want != nil {
							want = c.want(focus)
						}
						for _, sheet := range c.on {
							if got, n := colouredBar(t, path, sheet); got != want || want != "" && n != figure {
								t.Errorf("%s: %q, %v has the colour, want %q, %v\n%s", sheet, got, n, want, figure, said)
							}
						}
						if want == "" && !strings.Contains(said, "nothing does now") {
							t.Errorf("nothing stands out any more, and it was not said:\n%s", said)
						}
					})
				}
			}
		}
	}
}

// A chart deleted and another put in its place at once is not the one before.
func TestColourOfAChartInAnothersPlace(t *testing.T) {
	for _, editor := range []string{"never", "always"} {
		path := filepath.Join(t.TempDir(), "book.xlsx")
		sheetsRun(t, editor, "Kund,Utfall\nNordfjäll,6100\nHavsvik,4100\nBergdal,4000\n", "write", path, "Data", "--from", "csv")
		sheetsRun(t, editor, "", "chart", "add", path, "Data", "--title", "Havsvik växer")
		sheetsRun(t, editor, "chart delete Data!D1\nchart add Data --title 'Bergdal växer'\n", "do", path)
		if got := coloured(t, path, "Data"); got != "Bergdal" {
			t.Errorf("%s has the colour, want Bergdal", got)
		}
	}
}

// Whatever a title says, that the figures under it are others is said: once
// for each chart, however many cells changed.
func TestFiguresUnderATitleAreSaid(t *testing.T) {
	for _, editor := range []string{"never", "always"} {
		dir := t.TempDir()
		path := filepath.Join(dir, "book.xlsx")
		sheetsRun(t, editor, "Quarter,Return rate\nQ1 2026,9.1%\nQ2 2026,8.0%\nQ3 2026,6.6%\nQ4 2026,5.2%\n", "write", path, "Data", "--from", "csv")
		sheetsRun(t, editor, "", "chart", "add", path, "Data", "--title", "Our return rate is going down")
		lines := func(out string) (n []string) {
			for _, l := range strings.Split(out, "\n") {
				if strings.Contains(l, "Our return rate is going down") {
					n = append(n, l)
				}
			}
			return n
		}
		fresh, _ := os.ReadFile(path)
		for _, c := range []struct {
			stdin string
			args  []string
			want  []string // in the one line; none: no line
		}{
			{"", []string{"set", "@", "Data!B5", "12%"}, []string{"Q4 2026 5.2% → 12%"}},
			{"", []string{"set", "@", "Data!B2", "5%", "Data!B3", "6%", "Data!B4", "8%", "Data!B5", "12%"}, []string{"4 of 4 figures", "Q4 2026 5.2% → 12%"}},
			{"set Data!B2 5%\nset Data!B3 6%\nset Data!B5 12%\nset Data!B5 13%\n", []string{"do", "@"}, []string{"3 of 4 figures", "Q4 2026 5.2% → 13%"}},
			{"Q1 2027,12%\n", []string{"write", "@", "Data", "--append", "--from", "csv"}, []string{"Q1 2027 12%"}},
			{"", []string{"rows", "delete", "@", "Data!5"}, []string{"Q4 2026"}},
			{"", []string{"sort", "@", "Data", "Return rate"}, nil},
			{"", []string{"set", "@", "Data!F40", "1"}, nil},
			{"", []string{"set", "@", "Data!B5", "5.2%"}, nil},
			{"", []string{"sheet", "copy", "@", "Data", "Kopia"}, nil},
		} {
			os.WriteFile(path, fresh, 0o644)
			args := slices.Clone(c.args)
			for i := range args {
				if args[i] == "@" {
					args[i] = path
				}
			}
			got := lines(sheetsRun(t, editor, c.stdin, args...))
			if len(got) > 1 || len(got) == 0 != (c.want == nil) {
				t.Errorf("%v %s: %d lines, want one or none\n%s", c.args, c.stdin, len(got), strings.Join(got, "\n"))
				continue
			}
			for _, w := range c.want {
				if !strings.Contains(got[0], w) {
					t.Errorf("%v: %q does not say %q", c.args, got[0], w)
				}
			}
		}
		// Its own words follow the data: nothing to say.
		os.WriteFile(path, fresh, 0o644)
		sheetsRun(t, editor, "", "chart", "delete", path, "Data!D1")
		sheetsRun(t, editor, "", "chart", "add", path, "Data")
		if out := sheetsRun(t, editor, "", "set", path, "Data!B5", "12%"); strings.Contains(out, "5.2%") {
			t.Errorf("a title of its own is held to the figures it had:\n%s", out)
		}
	}
}
