// Command oracle asks real Excel what a workbook's formulas give, and holds
// sheets to its answers. docs/excel-oracle.md is its guide; run it through
// scripts/oracle.sh, which takes the secret Graph needs from sec.
package main

import (
	"crypto/sha256"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strings"
	"sync"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const usage = `oracle asks real Excel, and holds sheets to its answers.

  oracle ask <book.xlsx> [--all]           ask Excel for the web about a workbook, and compare
  oracle fetch --out <dir> <files, dirs>   ask about many, and keep the answers (goes on where it stopped)
  oracle compare --in <dir>                compare the answers kept in a folder (no network)
  oracle product [--out <file>]            compare the recorded cases through sheets' own files (no network)
  oracle record                            record Excel's answers to the case lists, as the tests' fixtures
  oracle record --from-raw                 write those fixtures again from the answers kept (no network)
  oracle record-edits [<name>]             record what desktop Excel does with the edits in excel-edits/cases
  oracle record-typed                      record how desktop Excel stores each case formula typed into a cell
  oracle record-follow [--keep-before] [<name> ...]   record where desktop Excel moves what names cells
  oracle follow-book <out.xlsx>            write the workbook record-follow starts from (no network)
  oracle desktop --out <dir> <files, dirs> open files in desktop Excel: does it open, what it saves, a PDF
  oracle plant                             show that a wrong value, a broken file and a missing prefix are caught
  oracle book <out.xlsx>                   write the case lists' data, to try a finding's formula on (no network)
  oracle check-cases                       find the case formulas Excel will not load (one spoils the workbook)
  oracle refusals [<text> ...]             ask again what makes Excel call a file damaged (excel/refusals.go)
  oracle loads [--web] [<function> ...]    type the formulas of excel_loads.txt again: which does Excel not take
  oracle try --in <file>                   type a file's formulas into desktop Excel, and print how it stores and shows them
  oracle clean                             delete uploads a stopped run left behind
`

// newGraph is excel.NewGraph, or a test's.
var newGraph = excel.NewGraph

func main() {
	if len(os.Args) < 2 {
		fmt.Fprint(os.Stderr, usage)
		os.Exit(2)
	}
	cmds := map[string]func([]string) error{"ask": ask, "fetch": fetch, "compare": compareKept, "product": product, "record": record, "record-edits": recordEdits, "record-typed": recordTyped, "record-follow": recordFollow, "follow-book": func(a []string) error {
		b, err := followBook()
		if err != nil {
			return err
		}
		return os.WriteFile(a[0], b, 0o644)
	}, "desktop": desktop, "try": try, "plant": plant, "check-cases": checkCases, "refusals": refusals, "loads": loads, "book": caseBook, "clean": clean}
	f := cmds[os.Args[1]]
	if f == nil {
		fmt.Fprint(os.Stderr, usage)
		os.Exit(2)
	}
	if err := f(os.Args[2:]); err != nil {
		fmt.Fprintln(os.Stderr, "oracle:", err)
		os.Exit(1)
	}
}

// parse reads flags wherever they stand among the arguments.
func parse(fs *flag.FlagSet, args []string) []string {
	var rest []string
	for {
		fs.Parse(args)
		if fs.NArg() == 0 {
			return rest
		}
		rest, args = append(rest, fs.Arg(0)), fs.Args()[1:]
	}
}

// caseBook writes the sheet D the case lists read, for a finding's repro.
func caseBook(args []string) error {
	if len(args) != 1 {
		return errors.New("book takes the file to write")
	}
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return err
	}
	b, err := excel.CaseBook(data, nil)
	if err != nil {
		return err
	}
	return os.WriteFile(args[0], b, 0o644)
}

func ask(args []string) error {
	fs := flag.NewFlagSet("ask", flag.ExitOnError)
	all := fs.Bool("all", false, "list every difference")
	files := parse(fs, args)
	if len(files) != 1 {
		return errors.New("ask takes one workbook")
	}
	data, err := os.ReadFile(files[0])
	if err != nil {
		return err
	}
	g, err := newGraph()
	if err != nil {
		return err
	}
	c, src, err := askAbout(g, filepath.Base(files[0]), data)
	if code, ok := excel.WillNotOpen(err); ok {
		return fmt.Errorf("Excel will not open %s: %s (on a desktop it would ask to repair it)", files[0], code)
	}
	if err != nil {
		return err
	}
	limit := 20
	if *all {
		limit = 0
	}
	c.print(os.Stdout, filepath.Base(files[0]), limit)
	fmt.Printf("  asked %s; %d calls\n", src, g.Calls.Load())
	if c.Counts["differ"]+c.Counts["unprefixed"]+c.Counts["stored"] > 0 {
		os.Exit(1)
	}
	return nil
}

func askAbout(g *excel.Graph, name string, data []byte) (*Comparison, excel.Source, error) {
	r, err := g.Ask(uploadName(name), data)
	if err != nil {
		return nil, excel.Source{}, err
	}
	c, err := compare(data, webAnswers{r})
	return c, r.Source, err
}

// uploadName keeps two runs' uploads apart.
func uploadName(name string) string {
	return fmt.Sprintf("%d-%d-%s.xlsx", os.Getpid(), time.Now().UnixNano()%1e9, fmt.Sprintf("%x", sha256.Sum256([]byte(name)))[:8])
}

// Kept is one file's answers, as fetch keeps them.
type Kept struct {
	File    string       `json:"file"`
	Sum     string       `json:"sha256"`
	Refused string       `json:"refused,omitempty"` // Excel would not open it: its code
	Error   string       `json:"error,omitempty"`   // no answer, for another reason
	Seconds float64      `json:"seconds"`
	Reply   *excel.Reply `json:"reply,omitempty"`
}

// workbooks lists the .xlsx files among files and folders.
func workbooks(paths []string, match string) ([]string, error) {
	var out []string
	for _, p := range paths {
		err := filepath.WalkDir(p, func(f string, d os.DirEntry, err error) error {
			if err != nil || d.IsDir() || !strings.EqualFold(filepath.Ext(f), ".xlsx") || strings.HasPrefix(d.Name(), "~$") {
				return err
			}
			if ok, _ := filepath.Match(match, d.Name()); ok {
				out = append(out, f)
			}
			return nil
		})
		if err != nil {
			return nil, err
		}
	}
	sort.Strings(out)
	return out, nil
}

// keptName names a file's answers after its last parts, readably.
func keptName(f string) string {
	abs, _ := filepath.Abs(f)
	parts := strings.Split(strings.TrimSuffix(abs, filepath.Ext(abs)), "/")
	name := strings.Join(parts[max(0, len(parts)-4):], "~")
	return fmt.Sprintf("%s-%s.json", name, fmt.Sprintf("%x", sha256.Sum256([]byte(abs)))[:6])
}

func fetch(args []string) error {
	fs := flag.NewFlagSet("fetch", flag.ExitOnError)
	out := fs.String("out", "", "folder for the answers")
	jobs := fs.Int("jobs", 4, "sessions at once (Graph refuses more now and then)")
	match := fs.String("match", "*", "only files whose name matches this pattern")
	limit := fs.Int("limit", 0, "stop after this many files (0: all)")
	paths := parse(fs, args)
	files, err := workbooks(paths, *match)
	if err != nil {
		return err
	}
	if *out == "" || len(files) == 0 {
		return errors.New("fetch wants --out <dir> and workbooks")
	}
	if *limit > 0 && len(files) > *limit {
		files = files[:*limit]
	}
	if err := os.MkdirAll(*out, 0o755); err != nil {
		return err
	}
	g, err := newGraph()
	if err != nil {
		return err
	}
	var mu sync.Mutex
	var wg sync.WaitGroup
	todo := make(chan string)
	n, had, refused, failed := 0, 0, 0, 0
	start := time.Now()
	for range *jobs {
		wg.Add(1)
		go func() {
			defer wg.Done()
			for f := range todo {
				k, before, err := fetchOne(g, f, filepath.Join(*out, keptName(f)))
				mu.Lock()
				n++
				switch {
				case err != nil:
					failed++
					fmt.Printf("%s: %v\n", f, err)
				case before:
					had++
				case k.Refused != "":
					refused++
					fmt.Printf("%s: Excel would not open it: %s\n", f, k.Refused)
				case k.Error != "":
					failed++
					fmt.Printf("%s: no answer: %s\n", f, k.Error)
				}
				if n%25 == 0 {
					fmt.Printf("%d of %d, %s\n", n, len(files), time.Since(start).Round(time.Second))
				}
				mu.Unlock()
			}
		}()
	}
	for _, f := range files {
		todo <- f
	}
	close(todo)
	wg.Wait()
	fmt.Printf("%d workbooks: %d answered now, %d before, %d refused, %d without an answer; %d calls in %s\n", n, n-had-refused-failed, had, refused, failed, g.Calls.Load(), time.Since(start).Round(time.Second))
	return nil
}

func fetchOne(g *excel.Graph, file, out string) (*Kept, bool, error) {
	data, err := os.ReadFile(file)
	if err != nil {
		return nil, false, err
	}
	sum := fmt.Sprintf("%x", sha256.Sum256(data))
	if b, err := os.ReadFile(out); err == nil {
		var k Kept
		if json.Unmarshal(b, &k) == nil && k.Sum == sum && k.Error == "" {
			return &k, true, nil
		}
	}
	t := time.Now()
	k := &Kept{File: file, Sum: sum}
	k.Reply, err = g.Ask(uploadName(file), data)
	k.Seconds = time.Since(t).Seconds()
	if code, ok := excel.WillNotOpen(err); ok {
		k.Refused = code
	} else if err != nil {
		k.Error = err.Error()
	}
	return k, false, writeJSON(out, k)
}

func writeJSON(file string, v any) error {
	b, err := json.Marshal(v)
	if err != nil {
		return err
	}
	return os.WriteFile(file, append(b, '\n'), 0o644)
}

// compareKept compares every workbook a folder keeps answers for.
func compareKept(args []string) error {
	fs := flag.NewFlagSet("compare", flag.ExitOnError)
	in := fs.String("in", "", "folder fetch kept answers in")
	out := fs.String("out", "", "where to write every comparison, as JSON lines")
	quiet := fs.Bool("quiet", false, "print the totals only")
	parse(fs, args)
	files, _ := filepath.Glob(filepath.Join(*in, "*.json"))
	if len(files) == 0 {
		return errors.New("compare wants --in <dir>, a folder fetch kept answers in")
	}
	total := map[string]int{}
	formulas, compared := 0, 0
	unknownBy, usedBy := map[string]int{}, map[string]int{}
	var lines []string
	for _, f := range files {
		b, err := os.ReadFile(f)
		if err != nil {
			return err
		}
		var k Kept
		if err := json.Unmarshal(b, &k); err != nil {
			return fmt.Errorf("%s: %w", f, err)
		}
		if k.Reply == nil {
			total["files Excel gave no answers for"]++
			continue
		}
		data, err := os.ReadFile(k.File)
		if err != nil {
			return err
		}
		if fmt.Sprintf("%x", sha256.Sum256(data)) != k.Sum {
			return fmt.Errorf("%s changed since Excel was asked about it: fetch again", k.File)
		}
		c, err := compare(data, webAnswers{k.Reply})
		if err != nil {
			fmt.Printf("%s: %v\n", k.File, err)
			total["files not compared"]++
			continue
		}
		compared++
		formulas += c.Formulas
		for kind, n := range c.Counts {
			total[kind] += n
		}
		for _, o := range c.All {
			for _, fn := range o.Fns {
				usedBy[fn]++
				if o.Kind == "unknown" {
					unknownBy[fn]++
				}
			}
		}
		if !*quiet && c.Counts["differ"]+c.Counts["unprefixed"] > 0 {
			c.print(os.Stdout, filepath.Base(k.File), 5)
		}
		j, _ := json.Marshal(struct {
			File string `json:"file"`
			*Comparison
		}{k.File, c})
		lines = append(lines, string(j))
	}
	fmt.Printf("%d workbooks compared, %d formulas:", compared, formulas)
	for _, k := range sortedKeys(total) {
		fmt.Printf(" %s %d;", k, total[k])
	}
	fmt.Println()
	fmt.Print("unknown, by function (of its uses):")
	names := sortedKeys(unknownBy)
	slices.SortStableFunc(names, func(a, b string) int { return unknownBy[b] - unknownBy[a] })
	for i, f := range names {
		if i == 30 {
			fmt.Printf(" … and %d more", len(names)-i)
			break
		}
		fmt.Printf(" %s %d/%d", f, unknownBy[f], usedBy[f])
	}
	fmt.Println()
	if *out != "" {
		return os.WriteFile(*out, []byte(strings.Join(lines, "\n")+"\n"), 0o644)
	}
	return nil
}

func sortedKeys[V any](m map[string]V) []string {
	out := make([]string, 0, len(m))
	for k := range m {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}

func clean([]string) error {
	g, err := newGraph()
	if err != nil {
		return err
	}
	n, err := g.Clean()
	fmt.Printf("deleted %d uploads\n", n)
	return err
}
