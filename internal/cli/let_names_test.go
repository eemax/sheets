package cli

import (
	"bytes"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

// Names of LET and LAMBDA that read as columns, cells or words for them go through
// every edit as long names no cell is called do, in both editors: the same formulas
// with the one kind of name and the other, the same edits, the same results.
// SEED=n for others, ROUNDS=n for more.
func TestLetNamesThroughEdits(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	number := func(name string, or int) int {
		if n, err := strconv.Atoi(os.Getenv(name)); err == nil {
			return n
		}
		return or
	}
	few := 6
	if raceSlow > 1 {
		few = 2
	}
	seed, rounds := number("SEED", 1), number("ROUNDS", few)
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			for i := range rounds {
				letNamesRound(t, int64(seed*1000+i))
			}
		})
	}
}

var letNamesPool = []string{"s", "e", "a", "b", "c", "r", "d", "C", "R", "S", "row", "col", "ROW", "tax", "ab", "xfd", "B9", "a1", "k2", "E", "f", "n", "x", "k"}

// letName is a place for a name in the forms below; the long one it stands for is n<i>_long.
var letName = regexp.MustCompile(`‹(\d)›`)

var letForms = []string{
	"=LET(‹0›,%[1]s,‹1›,%[2]s,SUM(‹0›:‹1›))",
	"=LET(‹0›,%[1]s,SUM(‹0›:%[2]s))",
	"=LET(‹0›,%[1]s,SUM(%[2]s:‹0›)*2)",
	"=LET(‹0›,%[1]s,LET(‹1›,%[2]s,SUM(‹0›:‹1›)))+SUM(B:B)",
	"=LET(‹0›,%[1]s,LET(‹0›,%[2]s,SUM(‹0›:B5))+SUM(‹0›:B5))",
	"=LAMBDA(‹0›,‹1›,SUM(‹0›:‹1›)+ROWS(‹0›:‹1›))(%[1]s,%[2]s)",
	"=LET(‹0›,LAMBDA(‹1›,SUM(%[1]s:‹1›)),‹0›(%[2]s))",
	"=SUM(LET(‹0›,%[1]s,‹0›):%[2]s)+LET(‹1›,2,‹1›*3)",
	"=LET(‹0›,%[1]s,SUM(J:J,%[2]s)*‹0›)",
	"=SUM(MAP(%[1]s:%[2]s,LAMBDA(‹0›,SUM(B$2:‹0›))))",
	"=REDUCE(0,%[1]s:%[2]s,LAMBDA(‹0›,‹1›,‹0›+‹1›))",
	"=LET(‹0›,D!%[1]s,SUM(‹0›:D!%[2]s))",
}

func letNamesRound(t *testing.T, seed int64) {
	t.Helper()
	rng := rand.New(rand.NewSource(seed))
	dir := t.TempDir()
	books := []string{filepath.Join(dir, "short.xlsx"), filepath.Join(dir, "long.xlsx")}
	run := func(in string, args ...string) (string, int) {
		var out bytes.Buffer
		code := Main(args, strings.NewReader(in), &out, &out)
		return out.String(), code
	}
	var done []string
	each := func(what, in string, args func(book string) []string) {
		t.Helper()
		done = append(done, what)
		var outs [2]string
		var codes [2]int
		for i, b := range books {
			outs[i], codes[i] = run(in, args(b)...)
			if strings.Contains(outs[i], "_xl") {
				t.Fatalf("seed %d: %v says a mark of the file: %s", seed, done, outs[i])
			}
		}
		if codes[0] != codes[1] {
			t.Fatalf("seed %d: %v: with short names\n%s\nwith long ones\n%s", seed, done, outs[0], outs[1])
		}
	}
	rows := "Name\tUnits\tPrice\tMore\n"
	for i := range 8 {
		rows += fmt.Sprintf("n%d\t%d\t%d\t%d\n", i, rng.Intn(50), rng.Intn(50), rng.Intn(50))
	}
	each("write", rows, func(b string) []string { return []string{"write", b, "D!A1"} })

	// The formulas: each with two names that differ whatever their case.
	short := map[string][2]string{}
	set := [2][]string{}
	for i := range 6 {
		p, q := letNamesPool[rng.Intn(len(letNamesPool))], ""
		for q == "" || strings.EqualFold(p, q) {
			q = letNamesPool[rng.Intn(len(letNamesPool))]
		}
		form := letForms[rng.Intn(len(letForms))]
		if strings.Contains(form, "‹0›(") && formula.IsFunction(strings.ToUpper(p)) {
			p = "rows_" // called, the function goes before the name
		}
		col := string(rune('B' + rng.Intn(3)))
		form = fmt.Sprintf(form, fmt.Sprint(col, 2+rng.Intn(3)), fmt.Sprint(col, 5+rng.Intn(4)))
		long := fmt.Sprintf("q%dzz", i)
		short[long] = [2]string{p, q}
		at := fmt.Sprintf("D!H%d", 2+i)
		set[0] = append(set[0], at, letName.ReplaceAllStringFunc(form, func(m string) string {
			name := short[long][m[len("‹")]-'0']
			if rng.Intn(4) == 0 && len(name) == 1 { // the other case is the same name
				name = map[bool]string{true: strings.ToUpper(name), false: strings.ToLower(name)}[strings.ToUpper(name) != name]
			}
			return name
		}))
		set[1] = append(set[1], at, letName.ReplaceAllString(form, long+"_$1"))
	}
	for i, b := range books {
		if out, code := run("", append([]string{"set", b}, set[i]...)...); code != 0 {
			t.Fatalf("seed %d: %q: %s", seed, set[i], out)
		}
	}
	longName := regexp.MustCompile(`q\dzz_\d`)
	same := func() {
		t.Helper()
		sheets, _ := run("", "info", books[1], "--json")
		sheet := "D"
		if strings.Contains(sheets, `"Data 2"`) {
			sheet = "Data 2"
		}
		for _, how := range [][]string{{"--formulas"}, nil} {
			var outs [2]string
			for i, b := range books {
				outs[i], _ = run("", append([]string{"read", b, "'" + sheet + "'!A1:Z24", "--format", "tsv"}, how...)...)
			}
			outs[1] = longName.ReplaceAllStringFunc(outs[1], func(m string) string { return short[m[:4]][m[5]-'0'] })
			if how != nil { // names may be typed in either case
				outs[0], outs[1] = strings.ToUpper(outs[0]), strings.ToUpper(outs[1])
			}
			if outs[0] != outs[1] || strings.Contains(outs[0], "_XL") {
				t.Fatalf("seed %d: after %v of %q\nwith short names\n%s\nwith long ones\n%s", seed, done, set[0], outs[0], outs[1])
			}
		}
	}
	same()
	sheet := "D"
	for range 5 {
		row, col := 2+rng.Intn(9), string(rune('A'+rng.Intn(6)))
		var args []string
		on := "'" + sheet + "'!"
		switch rng.Intn(9) {
		case 0:
			args = []string{"cols", "insert", "", on + col}
		case 1:
			args = []string{"cols", "delete", "", on + col}
		case 2:
			args = []string{"rows", "insert", "", on + fmt.Sprint(row)}
		case 3:
			args = []string{"rows", "delete", "", on + fmt.Sprint(row)}
		case 4:
			args = []string{"sort", "", on + "A2:N9", "C:desc"}
		case 5:
			args = []string{"copy", "", on + "G2:K7", on + "P" + fmt.Sprint(row)}
		case 6:
			args = []string{"move", "", on + "G2:K7", on + "S" + fmt.Sprint(row)}
		case 7:
			if sheet == "Data 2" {
				continue
			}
			args = []string{"sheet", "rename", "", "D", "Data 2"}
			sheet = "Data 2"
		case 8:
			args = []string{"set", "", on + "C" + fmt.Sprint(row), fmt.Sprint(rng.Intn(90))}
		}
		each(strings.Join(args, " "), "", func(b string) []string {
			out := append([]string{}, args...)
			for i := range out {
				if out[i] == "" {
					out[i] = b
				}
			}
			return out
		})
		same()
	}
}
