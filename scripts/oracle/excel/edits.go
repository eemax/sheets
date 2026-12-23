package excel

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Edit is a small workbook and one change to it, written twice: as
// AppleScript desktop Excel runs, and as sheets commands that ask for the
// same.
type Edit struct {
	Name     string
	About    []string // the lines that start with #
	Before   []byte
	Script   []string   // AppleScript; wb is the workbook, s its first sheet
	Commands [][]string // sheets' arguments; BOOK stands for the file, and what follows "<" is its input; none for one asked to know
	Tables   bool       // the answer tells of its tables' filters, styles, totals and formulas too
	Linked   bool       // and of its sparklines, the shapes that show a cell, and its hidden rows
	Looks    bool       // and of its cells' borders
	Rules    bool       // and its conditional formats, by rank
	Filters  bool       // and its filters as the file has them, with the rows hidden
	Formats  bool       // and its cells' number formats
	NoCells  bool       // and nothing of its cells
	Only     string     // the one sheet the answer tells of, "" for all
	Repeat   int        // how often to run sheets, whose result may change from run to run
}

// ReadEdit reads a scenario: lines of cells (A1, a tab, a value as answers
// write them, or =, ~= or {= and a formula) after "sheet: <name>"; "merge:
// <range>"; "book: <file>" to start from a file of the repo instead; "excel:
// <AppleScript>"; "sheets: <JSON array of arguments>"; "repeat: <n>"; "show:
// tables" to have all of its tables compared, "show: linked" its sparklines,
// the shapes that show a cell, and its hidden rows, "show: looks" its cells'
// borders, "show: rules" its conditional formats in their order, "show: filters"
// its filters as the file has them with the rows hidden, "show: formats" its
// cells' number formats; "show: no cells" leaves the cells out, and
// "show: only <sheet>" every other sheet's cells and formats.
func ReadEdit(file, root string) (*Edit, error) {
	b, err := os.ReadFile(file)
	if err != nil {
		return nil, err
	}
	e := &Edit{Name: strings.TrimSuffix(filepath.Base(file), ".txt"), Repeat: 1}
	w := NewWriter()
	w.Kept = true
	made := false
	for i, line := range strings.Split(string(b), "\n") {
		bad := func(err any) error { return fmt.Errorf("%s:%d: %v", file, i+1, err) }
		if line == "" {
			continue
		}
		if strings.HasPrefix(line, "#") {
			e.About = append(e.About, strings.TrimSpace(line[1:]))
			continue
		}
		if at, val, ok := strings.Cut(line, "\t"); ok {
			r, c, ok := grid.ParseCell(at)
			if !ok || !made {
				return nil, bad("want sheet: before a cell, and a cell before the tab")
			}
			switch {
			case strings.HasPrefix(val, "~="):
				w.Formula(r, c, val[2:], Dynamic)
			case strings.HasPrefix(val, "{="):
				w.Formula(r, c, val[2:], Legacy)
			case strings.HasPrefix(val, "="):
				w.Formula(r, c, val[1:], Plain)
			default:
				v, err := ParseValue(val)
				if err != nil {
					return nil, bad(err)
				}
				w.Cell(r, c, v, "")
			}
			continue
		}
		word, rest, _ := strings.Cut(line, ": ")
		switch word {
		case "sheet":
			w.Sheet(rest)
			made = true
		case "merge":
			w.sheets[len(w.sheets)-1].tail = `<mergeCells count="1"><mergeCell ref="` + rest + `"/></mergeCells>`
		case "book":
			if e.Before, err = os.ReadFile(filepath.Join(root, rest)); err != nil {
				return nil, bad(err)
			}
		case "excel":
			e.Script = append(e.Script, rest)
		case "sheets":
			var args []string
			if err := json.Unmarshal([]byte(rest), &args); err != nil {
				return nil, bad(err)
			}
			e.Commands = append(e.Commands, args)
		case "show":
			switch rest {
			case "tables":
				e.Tables = true
			case "linked":
				e.Linked = true
			case "looks":
				e.Looks = true
			case "rules":
				e.Rules = true
			case "filters":
				e.Filters = true
			case "formats":
				e.Formats = true
			case "no cells":
				e.NoCells = true
			default:
				if name, ok := strings.CutPrefix(rest, "only "); ok {
					e.Only = name
					break
				}
				return nil, bad("show: takes tables, linked, looks, rules, filters, formats, no cells or only <sheet>")
			}
		case "repeat":
			if _, err := fmt.Sscan(rest, &e.Repeat); err != nil {
				return nil, bad(err)
			}
		default:
			return nil, bad("cannot read " + line)
		}
	}
	if made {
		if e.Before, err = w.Bytes(); err != nil {
			return nil, err
		}
	}
	if e.Before == nil || len(e.Script) == 0 {
		return nil, fmt.Errorf("%s: wants a workbook and excel: lines", file)
	}
	return e, nil
}

// ReadEdits reads every scenario in a folder.
func ReadEdits(dir, root string) ([]*Edit, error) {
	files, _ := filepath.Glob(filepath.Join(dir, "*.txt"))
	sort.Strings(files)
	var out []*Edit
	for _, f := range files {
		e, err := ReadEdit(f, root)
		if err != nil {
			return nil, err
		}
		out = append(out, e)
	}
	return out, nil
}

var quoted = regexp.MustCompile(`'([A-Za-z_]+)'!`)

// Dump writes what a workbook holds, a line for each cell with a value or a
// formula (its kind, and what an array fills), each merge, note and table.
func (b *Book) Dump() []string {
	var out []string
	for _, s := range b.Sheets {
		out = append(out, "sheet "+s.Name)
		for _, c := range s.Sorted() {
			if c.V.Kind == Blank && c.Formula == "" {
				continue
			}
			v := c.V
			if v.Kind == Number {
				v, _ = ParseValue(fmt.Sprintf("%.14e", v.Num)) // the digits Excel shows
			}
			line := grid.CellName(c.Row, c.Col) + "\t" + v.String()
			// Excel drops the quotes a sheet's name does not need.
			f := quoted.ReplaceAllString(c.Formula, "$1!")
			switch c.Kind {
			case Plain:
				line += "\tplain =" + f
				if c.Marked {
					line += "\t(marked as a dynamic array's)"
				}
			case Legacy, Dynamic:
				line += fmt.Sprintf("\t%s =%s in %s:%s", c.Kind, f, grid.CellName(c.Fill.R1, c.Fill.C1), grid.CellName(c.Fill.R2, c.Fill.C2))
			}
			out = append(out, line)
		}
		merges := append([]string{}, s.Merges...)
		sort.Strings(merges)
		for _, m := range merges {
			out = append(out, "merge "+m)
		}
		var notes []string
		for at, t := range s.Notes {
			notes = append(notes, fmt.Sprintf("note %s %q", at, t))
		}
		sort.Strings(notes)
		out = append(out, notes...)
		for _, t := range s.Tables {
			out = append(out, fmt.Sprintf("table %s %s %q", t.Name, t.Ref, t.Columns))
		}
		// Hidden lines are told of on a sheet with an outline, which hides them.
		if slices.ContainsFunc(s.Lines, func(l Line) bool { return l.Level > 0 || l.Folded }) {
			for _, l := range s.Lines {
				out = append(out, l.String())
			}
			if s.Above {
				out = append(out, "summary rows above")
			}
			if s.Left {
				out = append(out, "summary columns left")
			}
		}
	}
	return out
}

// Shows is what the answer to the edit tells of a workbook.
func (e *Edit) Shows(b *Book) []string {
	if sh := b.Sheet(e.Only); e.Only != "" && sh != nil {
		one := *b
		one.Sheets = []*Sheet{sh}
		b = &one
	}
	var out []string
	if !e.NoCells {
		out = b.Dump()
	}
	if e.Filters {
		out = append(out, b.filtered()...)
	}
	if e.Formats {
		out = append(out, b.formats()...)
	}
	if e.Linked {
		out = append(out, b.linked()...)
	}
	if e.Looks {
		out = append(out, b.looks()...)
	}
	if e.Rules {
		out = append(out, b.rules()...)
	}
	if !e.Tables {
		return out
	}
	for _, s := range b.Sheets {
		for _, t := range s.Tables {
			out = append(out, fmt.Sprintf("in %s: filter %s, style %s, totals %q, filled %q", t.Name, t.Filter, t.Style, t.Totals, t.Filled))
		}
	}
	return out
}

// EditAnswer is what Excel did with an Edit, as recorded.
type EditAnswer struct {
	Source  string
	Asked   string   // the sum of the scenario it answers: another needs asking again
	Refused []string // AppleScript lines Excel refused, and what it said
	After   []string // Dump of the workbook Excel saved
}

// Sum is the sum of what Excel is asked: the workbook's contents and the
// lines run.
func (e *Edit) Sum() string {
	h := sha256.New()
	if b, err := ReadBook(e.Before); err == nil {
		fmt.Fprintln(h, strings.Join(b.Dump(), "\n"))
	}
	fmt.Fprintln(h, strings.Join(e.Script, "\n"))
	return fmt.Sprintf("%x", h.Sum(nil))[:16]
}

const editHead = `# What desktop Excel does with the edit of this name in cases/, recorded by
# scripts/oracle.sh record-edits. Never edit this file by hand (docs/excel-oracle.md):
# the sum is of everything below it.
`

// Bytes writes a recorded answer.
func (a *EditAnswer) Bytes() []byte {
	var b strings.Builder
	fmt.Fprintf(&b, "desktop\t%s\nasked\t%s\n", a.Source, a.Asked)
	for _, r := range a.Refused {
		fmt.Fprintf(&b, "refused\t%s\n", strings.ReplaceAll(r, "\n", " "))
	}
	b.WriteString("after\n" + strings.Join(a.After, "\n") + "\n")
	return []byte(fmt.Sprintf("%ssum\t%x\n%s", editHead, sha256.Sum256([]byte(b.String())), b.String()))
}

// ParseEditAnswer reads a recorded answer, and refuses one changed by hand.
func ParseEditAnswer(name string, data []byte) (*EditAnswer, error) {
	_, rest, ok := strings.Cut(string(data), "\nsum\t")
	sum, body, ok2 := strings.Cut(rest, "\n")
	if !ok || !ok2 || fmt.Sprintf("%x", sha256.Sum256([]byte(body))) != sum {
		return nil, fmt.Errorf("%s: its sum is wrong: it was changed by hand. Record it again (docs/excel-oracle.md)", name)
	}
	head, after, ok := strings.Cut(body, "\nafter\n")
	if !ok {
		return nil, fmt.Errorf("%s: cannot read it", name)
	}
	a := &EditAnswer{After: strings.Split(strings.TrimSuffix(after, "\n"), "\n")}
	for _, l := range strings.Split(head, "\n") {
		k, v, _ := strings.Cut(l, "\t")
		switch k {
		case "desktop":
			a.Source = v
		case "asked":
			a.Asked = v
		case "refused":
			a.Refused = append(a.Refused, v)
		}
	}
	return a, nil
}

// Do runs an Edit in desktop Excel.
func (d *Desktop) Do(e *Edit) (*EditAnswer, []byte, error) {
	var lines strings.Builder
	lines.WriteString("set s to worksheet 1 of wb\n")
	for i, l := range e.Script {
		fmt.Fprintf(&lines, "try\n%s\non error m\nset res to res & \"%d \" & m & linefeed\nend try\n", l, i)
	}
	saved, res, err := d.Edit(e.Name+".xlsx", e.Before, lines.String(), "")
	if err != nil {
		return nil, nil, err
	}
	b, err := ReadBook(saved)
	if err != nil {
		return nil, saved, err
	}
	a := &EditAnswer{Source: d.Source.String(), Asked: e.Sum(), After: e.Shows(b)}
	for _, r := range strings.Split(res, "\n") {
		if n, msg, ok := strings.Cut(r, " "); ok {
			i := 0
			fmt.Sscan(n, &i)
			a.Refused = append(a.Refused, e.Script[i]+": "+msg)
		}
	}
	return a, saved, nil
}

// Broken says why Excel would call a workbook damaged, or "": a part that
// is not well formed or uses a prefix it does not declare, or what Refusals
// lists. It knows what Excel was seen to refuse, not all it would.
func Broken(data []byte) string {
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return err.Error()
	}
	for _, f := range z.File {
		switch path.Ext(f.Name) {
		case ".xml", ".rels", ".vml":
		default:
			continue
		}
		r, err := f.Open()
		if err != nil {
			return f.Name + ": " + err.Error()
		}
		d, any := xml.NewDecoder(r), false
		for {
			t, err := d.Token()
			if err == io.EOF && any {
				break
			}
			if err != nil {
				return f.Name + ": " + err.Error()
			}
			s, ok := t.(xml.StartElement)
			if !ok {
				continue
			}
			any = true
			// The decoder leaves a prefix nothing declares as the namespace.
			if sp := s.Name.Space; sp != "" && !strings.Contains(sp, ":") {
				return fmt.Sprintf("%s: the prefix %q is not declared", f.Name, sp)
			}
		}
	}
	if why := badChain(z); why != "" {
		return why
	}
	return refusal(data)
}

// badChain says what is wrong with the list of formula cells (calcChain): it
// may name cells with a formula and those an array fills, and must name one.
func badChain(z *zip.Reader) string {
	decode := func(name string, v any) bool {
		r, err := z.Open(name)
		if err != nil {
			return false
		}
		defer r.Close()
		return xml.NewDecoder(r).Decode(v) == nil
	}
	var chain struct {
		C []struct {
			R string `xml:"r,attr"`
			I string `xml:"i,attr"`
		} `xml:"c"`
	}
	if !decode("xl/calcChain.xml", &chain) {
		return ""
	}
	if len(chain.C) == 0 {
		return "calcChain is empty"
	}
	var book struct {
		Sheets []struct {
			ID  string `xml:"sheetId,attr"`
			Rel string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	var rels struct {
		R []struct {
			ID     string `xml:"Id,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	if !decode("xl/workbook.xml", &book) || !decode("xl/_rels/workbook.xml.rels", &rels) {
		return ""
	}
	at := map[string]string{}
	for _, r := range rels.R {
		at[r.ID] = path.Join("xl", r.Target)
		if strings.HasPrefix(r.Target, "/") {
			at[r.ID] = r.Target[1:]
		}
	}
	formulas := map[string]bool{} // "<sheetId>!<cell>"
	var arrays []func(id string, row, col int) bool
	for _, sh := range book.Sheets {
		var ws struct {
			C []struct {
				R string `xml:"r,attr"`
				F *struct {
					T   string `xml:"t,attr"`
					Ref string `xml:"ref,attr"`
				} `xml:"f"`
			} `xml:"sheetData>row>c"`
		}
		decode(at[sh.Rel], &ws)
		for _, c := range ws.C {
			if c.F == nil {
				continue
			}
			formulas[sh.ID+"!"+c.R] = true
			if rg, err := grid.ParseRange(c.F.Ref); err == nil && (c.F.T == "array" || c.F.T == "dataTable") {
				arrays = append(arrays, func(id string, row, col int) bool { return id == sh.ID && rg.Contains(row, col) })
			}
		}
	}
	id := ""
	for _, c := range chain.C {
		if c.I != "" {
			id = c.I
		}
		row, col, _ := grid.ParseCell(c.R)
		if !formulas[id+"!"+c.R] && !slices.ContainsFunc(arrays, func(in func(string, int, int) bool) bool { return in(id, row, col) }) {
			return "calcChain names " + c.R + " of sheet " + id + ", which holds no formula"
		}
	}
	return ""
}
