package cli

import (
	"bytes"
	"cmp"
	"encoding/csv"
	"fmt"
	"maps"
	"math/rand/v2"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/words"
	"github.com/xuri/excelize/v2"
)

func TestRandomInputAt(t *testing.T) {
	file := followBook(t, func(f *excelize.File) error { return f.SetCellFormula("Data", "E2", "@") })
	want := func(code int, part string, args ...string) {
		t.Helper()
		var out bytes.Buffer
		if got := Main(args, strings.NewReader(""), &out, &out); got != code || !strings.Contains(out.String(), part) {
			t.Fatalf("%v: want exit %d and %q, got %d: %s", args, code, part, got, out.String())
		}
	}
	want(1, "Excel cannot load =@", "check", file)
	want(0, "2\t?", "read", file, "Data!E2")
	want(0, "Excel cannot load =@", "set", file, "Data!A2", "changed")
	want(1, "Excel cannot load =@", "check", file)
	before, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	for _, f := range []string{"=@", "=@@", "=1+@", "=SUM(@)", "=SUM(@,1)"} {
		want(1, "nothing stands after @", "set", file, "Data!D3", f)
	}
	if after, err := os.ReadFile(file); err != nil || !bytes.Equal(before, after) {
		t.Fatalf("refusal changed file: %v", err)
	}
}

// TestRandomInput tries every command on each book, starting afresh each time.
// A refusal (e.g. formatting CSV) must leave the file alone; a successful
// edit must leave a readable book. TestMain makes panics loud. SEED=n ROUNDS=n.
func TestRandomInput(t *testing.T) {
	seed, _ := strconv.ParseUint(cmp.Or(os.Getenv("SEED"), "1"), 10, 64)
	rounds, _ := strconv.Atoi(cmp.Or(os.Getenv("ROUNDS"), "1"))
	base, err := chainBook(t, "by hand").Data()
	if err != nil {
		t.Fatal(err)
	}
	forms := slices.Clone(readingForms)
	for _, name := range slices.Sorted(maps.Keys(writes)) {
		switch name {
		case "chart set":
			forms = append(forms, "chart set B Calc!H2 --title Random")
		case "chart delete":
			forms = append(forms, "chart delete B Calc!H2")
		case "convert":
			forms = append(forms, "convert B O")
		default:
			if ff := sightForms[name]; len(ff) > 0 {
				forms = append(forms, ff[0])
			} else if f := sightExempt[name][0]; f != "" {
				forms = append(forms, f)
			} else if !slices.ContainsFunc(readingForms, func(f string) bool { return strings.HasPrefix(f+" ", name+" ") }) {
				t.Fatalf("no form for %s", name)
			}
		}
	}
	for round := range rounds {
		r := rand.New(rand.NewPCG(seed, uint64(round)))
		pick := func(ss ...string) string { return ss[r.IntN(len(ss))] }
		// Include syntax from a damaged file, not only formulas that
		// passed admission. CSV takes the same strings through quoting.
		tokens := []string{"@", "#", "!", "%", "(", ")", ",", ":", "A1", "$B$2", "A1#", "1", "2kg", `"a"`, `"`, "SUM(", "IF(", "LET(", "x", "{1,2}", "{", "}", "[", "]", "T[a]", "[@a]", "+", "-", "*", "/", "^", "&", "=", "<", ">", " ", "S!", "'a b'!", "'", "#REF!", "#N/A", "A:A", "1:1", "[1]S!A1", "LAMBDA(", "_xlfn.", "_xlpm.x", "TRUE", ".", "€", "é", "?", "~", `\`, "|", "\t", "_xlfn.SINGLE(", "_xlfn.ANCHORARRAY(", "XLOOKUP("}
		broken := func() string {
			var b strings.Builder
			for range 1 + r.IntN(9) {
				b.WriteString(pick(tokens...))
			}
			return b.String()
		}
		var data bytes.Buffer
		w := csv.NewWriter(&data)
		w.UseCRLF = r.IntN(2) == 0
		w.Write([]string{"Name", "State", "Units", "Kind", "Mark"})
		f, err := excelize.OpenReader(bytes.NewReader(base))
		if err != nil {
			t.Fatal(err)
		}
		for i := 2; i <= 9; i++ {
			n := strconv.Itoa(r.IntN(100))
			bad := broken()
			w.Write([]string{pick("n5", "雪", "a,b", "a\nb", `a"b`), pick("Open", "Shut"), n, pick("", "001", "=1+@", "05%", "1e20"), "=" + bad})
			ref := fmt.Sprintf("C%d", i)
			expr := pick(ref, "SUM(C2:"+ref+")", "IF("+ref+">0,1,0)", "@"+ref, "$C$2") + pick("+", "-", "*", "/") + n
			if i%2 == 0 {
				expr = bad
			}
			if err := f.SetCellFormula("Data", fmt.Sprintf("D%d", i), expr); err != nil {
				t.Fatal(err)
			}
		}
		w.Flush()
		buf, err := f.WriteToBuffer()
		f.Close()
		if err != nil {
			t.Fatal(err)
		}
		t.Run(fmt.Sprintf("%d-%d.csv", seed, round), func(t *testing.T) {
			randomInputCommands(t, forms, data.Bytes(), ".csv", ".xlsx")
		})
		t.Run(fmt.Sprintf("%d-%d.xlsx", seed, round), func(t *testing.T) {
			randomInputCommands(t, forms, buf.Bytes(), ".xlsx", ".csv")
		})
	}
}

func randomInputCommands(t *testing.T, forms []string, original []byte, ext, other string) {
	dir := t.TempDir()
	file := filepath.Join(dir, "Data"+ext)
	second := filepath.Join(dir, "other"+ext)
	if err := os.WriteFile(second, original, 0600); err != nil {
		t.Fatal(err)
	}
	for _, form := range forms {
		if err := os.WriteFile(file, original, 0600); err != nil {
			t.Fatal(err)
		}
		before := original
		for _, line := range strings.Split(form, "; ") {
			args, err := words.Texts(line)
			if err != nil {
				t.Fatal(err)
			}
			for i, a := range args {
				switch a {
				case "B":
					args[i] = file
				case "C":
					args[i] = second
				case "O":
					args[i] = filepath.Join(dir, "converted"+other)
				case "P":
					args[i] = filepath.Join(dir, "render.png")
				case "S", "S!A1", "read S", "view S":
					args[i] = strings.Replace(a, "S", "Data", 1)
				}
			}
			var out bytes.Buffer
			code := Main(args, strings.NewReader(sightInput[line]), &out, &out)
			if strings.Contains(out.String(), "was saved before the failure") || strings.Contains(out.String(), "went wrong inside") {
				t.Fatal(line, out.String())
			}
			after, err := os.ReadFile(file)
			if err != nil {
				t.Fatal(err)
			}
			mustWork := args[0] == "read" || args[0] == "info" || args[0] == "set"
			if code != 0 && (mustWork || code != 1 || out.Len() == 0 || !bytes.Equal(before, after)) {
				t.Fatalf("%s: exit %d: %s", line, code, out.String())
			}
			if !bytes.Equal(before, after) {
				before = after
				out.Reset()
				if Main([]string{"read", file}, strings.NewReader(""), &out, &out) != 0 {
					t.Fatalf("after %s: %s", line, out.String())
				}
			}
		}
	}
}
