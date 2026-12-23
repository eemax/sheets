package cli

import (
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"
)

// The tables a chart goes wrong on, each through add, three edits and render,
// with both editors: after every step the colour is on the bar it was given to
// (or on none), what is said is said, and the figures drawn are at the scale
// the chart states.
func TestHostileTables(t *testing.T) {
	type step struct {
		do     string  // the command's arguments, ; between them; FILE is the workbook
		bar    string  // the bar with the colour, "" for none
		figure float64 // and its figure
		says   string  // a line of the output, as a regexp
		never  string  // what it must not say
	}
	const none = "to (check|finish):"
	tables := []struct {
		name, csv string
		steps     []step
		drawn     string // what the chart's part has at the end, as a regexp
	}{
		{"repeated names", "Kund,Utfall\nHavsvik,1200\nSolvik,3000\nHavsvik,4100\nBergdal,2500\n", []step{
			{"chart;add;FILE;Data;--title;Havsvik tappar mest", "", 0, "nothing stands out", none},
			{"set;FILE;Data!A2;Havsvik Syd", "", 0, `now called|--focus Havsvik$|^change: 1 cell`, ""},
			{"chart;set;FILE;Data!D1;--focus;Havsvik", "Havsvik", 4100, "", none},
			{"sort;FILE;Data;Utfall", "Havsvik", 4100, "", none},
			{"set;FILE;Data!A3;Havsvik", "Havsvik", 4100, "Havsvik 2,500 new, Bergdal 2,500 gone", ""},
		}, `<c:dPt><c:idx val="3"/>`},
		{"two names corrected at once", "Kund,Utfall\nNordfjäll,6100\nSolvik,2300\nHavsvik,4100\nBergdal,4000\n", []step{
			{"chart;add;FILE;Data;--title;Havsvik tappar mest", "Havsvik", 4100, "Havsvik stands out", none},
			{"set;FILE;Data!A2;Havsvik;Data!A4;Nordfjäll", "Havsvik", 6100, "figures differ", ""},
			{"set;FILE;Data!A2;Nordfjäll;Data!A4;Havsvik", "Havsvik", 4100, "", ""},
			{"set;FILE;Data!A3;Solvik AB;Data!A4;Havsvik AB", "Havsvik AB", 4100, "^to finish: the title of the chart at Data!D1 still says Havsvik, now called Havsvik AB", ""},
		}, `<c:dPt><c:idx val="2"/>`},
		{"flat", "Kund,Utfall\nNordfjäll,5\nSolvik,5\nHavsvik,5\n", []step{
			{"chart;add;FILE;Data;--title;Havsvik står still", "Havsvik", 5, "Havsvik stands out", none},
			{"sort;FILE;Data;Kund", "Havsvik", 5, "", none},
			{"rows;insert;FILE;Data!3", "Havsvik", 5, "", none},
			{"rows;delete;FILE;Data!3", "Havsvik", 5, "", none},
		}, `<c:dPt><c:idx val="0"/>`},
		{"one row", "Kund,Utfall\nHavsvik,4100\n", []step{
			{"chart;add;FILE;Data;--title;Havsvik är ensam", "Havsvik", 4100, "Havsvik stands out", none},
			{"set;FILE;Data!B2;900", "Havsvik", 900, `Havsvik 4,100 → 900`, ""},
			{"rows;insert;FILE;Data!2", "Havsvik", 900, "", none},
			{"set;FILE;Data!A3;Solvik", "Solvik", 900, "still says Havsvik, now called Solvik", ""},
		}, `<c:dPt><c:idx val="0"/>`},
		{"hourly", "Tid,Order\n2026-12-01 08:00,4\n2026-12-01 09:00,9\n2026-12-01 10:00,6\n2026-12-01 11:00,7\n", []step{
			{"chart;add;FILE;Data;--title;Klockan nio är värst", "", 0, "added line chart", none},
			{"set;FILE;Data!B5;8", "", 0, `7 → 8`, ""},
			{"rows;delete;FILE;Data!2", "", 0, `4 gone`, ""},
			{"set;FILE;Data!B2;3", "", 0, `9 → 3`, ""},
		}, `formatCode="hh:mm"`},
		{"German headers", "Kunde,Umsatz in Tsd. €\nMüller,41000000\nGrün,23000000\nWeiß,12000000\n", []step{
			{"chart;add;FILE;Data;--focus;Grün", "Grün", 23000000, `"Umsatz .*nach Kunde"`, none},
			{"sort;FILE;Data;Kunde", "Grün", 23000000, "", none},
			{"set;FILE;Data!B2;24000000", "Grün", 24000000, "", ""},
			{"set;FILE;Data!A2;Grün AG", "Grün AG", 24000000, "", ""},
		}, `Umsatz in Tsd\. €.*formatCode="#,##0;-#,##0;0"`},
		{"a scale in words", "Kund,Omsättning (tkr)\nHavsvik,4100000\nSolvik,2300000\n", []step{
			{"chart;add;FILE;Data;--title;Havsvik är störst;--subtitle;Omsättning, mkr", "Havsvik", 4100000, "under the title: Omsättning, mkr", none},
			{"set;FILE;Data!B2;900000", "Havsvik", 900000, "4,100,000 → 900,000; Havsvik stands out and is no longer the largest: Solvik is", ""},
			{"sort;FILE;Data;Omsättning (tkr):desc", "Havsvik", 900000, "", none},
			{"set;FILE;Data!B3;5000000", "Havsvik", 5000000, "900,000 → 5,000,000", ""},
		}, `Omsättning, mkr.*formatCode="#,##0,;-#,##0,;0"`},
	}
	for _, c := range tables {
		for _, editor := range []string{"always", "never"} {
			t.Run(c.name+"/"+editor, func(t *testing.T) {
				t.Parallel()
				path := filepath.Join(t.TempDir(), "a.xlsx")
				sheetsRun(t, editor, c.csv, "write", path, "Data", "--from", "csv")
				for _, s := range c.steps {
					args := strings.Split(s.do, ";")
					args[slices.Index(args, "FILE")] = path
					out := sheetsRun(t, editor, "", args...)
					if !regexp.MustCompile("(?m)" + s.says).MatchString(out) {
						t.Errorf("%s does not say %s:\n%s", s.do, s.says, out)
					}
					if s.never != "" && regexp.MustCompile("(?m)^"+s.never).MatchString(out) {
						t.Errorf("%s says what it need not:\n%s", s.do, out)
					}
					if bar, figure := colouredBar(t, path, "Data"); bar != s.bar || s.bar != "" && figure != s.figure {
						t.Errorf("after %s the colour is on %q, %v; want %q, %v", s.do, bar, figure, s.bar, s.figure)
					}
				}
				drawn := ""
				rezip(t, path, func(name, part string) string {
					if strings.HasPrefix(name, "xl/charts/chart") {
						drawn = part
					}
					return part
				})
				if !regexp.MustCompile(c.drawn).MatchString(drawn) {
					t.Errorf("the chart has no %s:\n%s", c.drawn, drawn)
				}
				sheetsRun(t, editor, "", "check", path)
				png := filepath.Join(t.TempDir(), "a.png")
				if out := sheetsRun(t, editor, "", "render", path, "Data", "-o", png); !strings.Contains(out, "1 chart") || strings.Contains(out, "not drawn") {
					t.Errorf("render says %s", out)
				}
				if at, err := os.Stat(png); err != nil || at.Size() < 5000 {
					t.Error("nothing is drawn", err)
				}
			})
		}
	}
}
