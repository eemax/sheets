package cli

import (
	"bytes"
	"cmp"
	"encoding/csv"
	"encoding/json"
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
	"github.com/spf13/pflag"
)

// A command made again on another version of its workbook (see Change.Again in
// the package sheets) says the same of the same cells, which may stand
// elsewhere there. Which of its words are places, and what each is a place for,
// is told here, once, for all commands: leadWords. What cannot be told, or
// stands nowhere any more, is an error, never a guess.

// Lead tells where things of the workbook a command was written for stand in
// the one it is made again on.
type Lead interface {
	// Place leads a cell; with Col 0 a row, with Row 0 a column, with neither a
	// sheet. false when it is gone.
	Place(p xlsx.CellAt) (xlsx.CellAt, bool)
	// Formula leads the formula of the cell home, one of the cells of that a
	// command gives one formula; with no Row that of a sheet. An error, when what
	// it reads is gone or cannot be told.
	Formula(f string, home xlsx.CellAt, of grid.Range) (string, error)
	// Spread says what is wrong where a formula of the cell home, as it is led,
	// gives values to others too, and those cannot be told any more.
	Spread(f string, home xlsx.CellAt) error
	// Sorted tells whether rows of a sheet were reordered.
	Sorted(sheet string) bool
	// Aside tells whether a cell stands beside rows that were sorted or added,
	// where nothing stood then, so that Place has it go with them: at their left
	// (-1) or their right (1); in a column that was sorted along with them once, -1.
	// Stays is where the place is, whatever row stands there.
	Aside(p xlsx.CellAt) int
	// Beside tells whether a cell stands beside rows that were sorted or added, in a
	// column in which something stood then, so that Place has it stay. Broad is the
	// lead on which those rows went whole. Torn tells whether that puts any cells of a
	// range elsewhere that held nothing then.
	Beside(p xlsx.CellAt) Beside
	Broad() Lead
	Torn(sheet string, r grid.Range) bool
	Stays(p xlsx.CellAt) (xlsx.CellAt, bool)
	// Reported tells whether a cell stands right beside a row of a query's result
	// that is another now.
	Reported(p xlsx.CellAt) bool
	// Brought tells whether a cell there came on the way.
	Brought(p xlsx.CellAt) bool
}

// Beside is what a cell is that stands beside rows that were sorted or added,
// where its column held something: 0 for one that does not.
type Beside byte

const (
	BesideHeld  Beside = 1 << iota // it held something itself, and stayed
	BesideEmpty                    // it held nothing
)

type leader struct {
	Lead
	was *grid.Workbook // the command was written for
	now *grid.Workbook // and the one it is made on
	by  *beside
	// narrow is the lead by which its cells went, where the command goes by Broad.
	narrow Lead
	// took are the columns its words stood for then.
	took []Took
}

// what a word of a command is.
type wordKind byte

const (
	isPlain wordKind = iota
	isCells          // any cells: each where it went, in several commands when they came apart
	isBlock          // cells that have to stay together, as a formula's range does
	isSheet
	isText   // a formula where it begins with =, for the cells before it
	isKey    // a column by its header or its letter, maybe with :desc
	isAddr   // a link: to a place where it is one of the workbook
	isHeld   // cannot be led
	isFreeze // the cell that scrolls first, a number, or none
	isSpot   // the cell a chart stands on: a place, of no row
	isTable  // name=cells: a table for a query
	isColumn // a column by its header, with =something
	isDrawn  // what a chart draws: a column, as isKey, or its cells
)

type grammar struct {
	words []wordKind // the last goes for those after it
	pairs bool       // the words go two and two
	flags map[string]wordKind
	plain string // the flags that say nothing of any cell
}

// flag is what a flag's value is; false for one that is not known here.
func (g grammar) flag(name string) (wordKind, bool) {
	if k, ok := g.flags[name]; ok {
		return k, true
	}
	return isPlain, name == "json" || name == "dry-run" || slices.Contains(strings.Fields(g.plain), name)
}

// grammars has every command that can be made again, with all its flags: one that
// is not here is refused, and so is one of notLed. TestGrammars holds both to the
// commands there are.
var grammars = map[string]grammar{
	"set":          {words: []wordKind{isCells, isText}, pairs: true, plain: "raw"},
	"write":        {words: []wordKind{isBlock}, plain: "append clear from input raw"},
	"clear":        {words: []wordKind{isCells}, plain: "all format links notes"},
	"copy":         {words: []wordKind{isBlock, isBlock}, plain: "borders format look rules values"},
	"move":         {words: []wordKind{isBlock, isBlock}},
	"sort":         {words: []wordKind{isBlock, isKey}},
	"style":        {words: []wordKind{isCells, isPlain}, flags: map[string]wordKind{"unrecord": isHeld}, plain: "list show"},
	"cond":         {words: []wordKind{isCells, isText}, plain: "clear list"},
	"validate":     {words: []wordKind{isCells, isText}, flags: map[string]wordKind{"source": isText}, plain: "clear error list no-blank prompt warn"},
	"note":         {words: []wordKind{isCells, isPlain}, plain: "author list"},
	"link":         {words: []wordKind{isCells, isAddr}, plain: "list text tip"},
	"name":         {words: []wordKind{isBlock, isPlain}, flags: map[string]wordKind{"sheet": isSheet}, plain: "delete force list rename"},
	"replace":      {words: []wordKind{isPlain, isPlain, isCells}, plain: "case exact formulas limit regex"},
	"fill":         {words: []wordKind{isBlock, isText}, plain: "count right step until"},
	"filter":       {words: []wordKind{isBlock, isKey}, plain: "clear off reapply replace"},
	"fmt":          {flags: map[string]wordKind{"sheet": isSheet, "as": isColumn}, plain: "check list-presets preset reset"},
	"view":         {words: []wordKind{isSheet}, flags: map[string]wordKind{"freeze": isFreeze, "filter": isBlock, "hide": isBlock, "show": isBlock}, plain: "active gridlines tab zoom"},
	"read":         {words: []wordKind{isBlock}, plain: "format formulas full limit max-cols width"},
	"peek":         {words: []wordKind{isBlock}, plain: "sample"},
	"render":       {words: []wordKind{isBlock}, plain: "format max-cols max-rows no-headers output scale"},
	"rows insert":  {words: []wordKind{isBlock}, plain: "count"},
	"cols insert":  {words: []wordKind{isBlock, isText}, plain: "before count"},
	"sheet add":    {flags: map[string]wordKind{"after": isSheet, "before": isSheet}},
	"sheet rename": {words: []wordKind{isSheet, isPlain}},
	"sheet copy":   {words: []wordKind{isSheet, isPlain}, plain: "from"},
	"sheet delete": {words: []wordKind{isSheet}, plain: "force"},
	"sheet move":   {words: []wordKind{isSheet}, flags: map[string]wordKind{"after": isSheet, "before": isSheet}, plain: "first last"},
	"sheet hide":   {words: []wordKind{isSheet}},
	"sheet show":   {words: []wordKind{isSheet}},
	"sheet redate": {words: []wordKind{isSheet}, plain: "months"},
	"chart add":    {words: []wordKind{isBlock}, flags: map[string]wordKind{"against": isKey, "at": isSpot, "x": isKey, "y": isKey}, plain: "focus size stacked subtitle title type"},
	"chart set":    {words: []wordKind{isSpot}, flags: map[string]wordKind{"add": isDrawn, "against": isDrawn, "drop": isDrawn, "from": isHeld, "through": isHeld, "x": isDrawn, "y": isDrawn}, plain: "focus house subtitle title type"},
	"chart delete": {words: []wordKind{isSpot}},
	"chart list":   {words: []wordKind{isSheet}},
	"table add":    {words: []wordKind{isBlock, isPlain}, plain: "name no-header style total"},
	"table resize": {words: []wordKind{isPlain, isBlock}},
	"table rename": {},
	"table total":  {plain: "off"},
	"table style":  {},
	"table remove": {},
	"rows delete":  {words: []wordKind{isCells}},
	"cols delete":  {words: []wordKind{isCells}},
	"rows group":   {words: []wordKind{isBlock}, plain: "fold summary"},
	"rows ungroup": {words: []wordKind{isBlock}},
	"rows fold":    {words: []wordKind{isBlock}},
	"rows unfold":  {words: []wordKind{isBlock}},
	"cols group":   {words: []wordKind{isBlock}, plain: "fold summary"},
	"cols ungroup": {words: []wordKind{isBlock}},
	"cols fold":    {words: []wordKind{isBlock}},
	"cols unfold":  {words: []wordKind{isBlock}},
	"check":        {words: []wordKind{isBlock}, plain: "against fail-on fix receipt"},
	"lint":         {flags: map[string]wordKind{"sheet": isSheet}, plain: "fail-on rules"},
	"info":         {},
	"find":         {flags: map[string]wordKind{"sheet": isSheet}, plain: "case exact formulas limit regex"},
	"help":         {},
	"query":        {flags: map[string]wordKind{"into": isBlock, "table": isTable}, plain: "format limit schema with"},
	"diff":         {plain: "exit-code limit since"},
	"agent-docs":   {},
	"functions":    {},
}

// notLed are the commands that are made again only where nothing moved: which cells
// they are about is not told by their words.
var notLed = []string{"do", "script", "convert"}

// A Known is a command as a program may give it, and whether it can be made again.
type Known struct {
	Name  string
	Flags []string
	Led   bool // by its words; else only where nothing moved
}

// Commands are all those there are on a workbook a program holds.
func Commands() (out []Known) {
	var walk func(c *cobra.Command)
	walk = func(c *cobra.Command) {
		if _, no := notHeld[c.Name()]; no || c.Name() == "help" {
			return
		}
		if c.Runnable() && !c.HasSubCommands() {
			k := Known{Name: strings.Join(strings.Fields(c.CommandPath())[1:], " ")}
			_, k.Led = grammars[k.Name]
			c.LocalFlags().VisitAll(func(f *pflag.Flag) {
				if f.Name != "help" {
					k.Flags = append(k.Flags, f.Name)
				}
			})
			out = append(out, k)
		}
		for _, x := range c.Commands() {
			walk(x)
		}
	}
	walk((&app{}).root())
	return out
}

// leadStep gives the commands that do on another version of the workbook what
// step does on the one it was written for: one as a rule, several where the
// cells it is about came apart.
func leadStep(step HeldStep, l leader) ([]HeldStep, error) {
	a := &app{}
	root := a.root()
	cmd, rest, err := root.Find(step.Args)
	if err != nil || cmd == root {
		return []HeldStep{step}, nil // it says itself what is wrong with it
	}
	name := strings.Join(strings.Fields(cmd.CommandPath())[1:], " ")
	g, ok := grammars[name]
	if !ok {
		return nil, fmt.Errorf("%s: which cells it is about cannot be told from its words", name)
	}
	fs := cmd.Flags()
	fs.AddFlagSet(cmd.InheritedFlags())
	var words, flags []string
	var sheet string // the one its flags are about
	pos := rest
	// Its words first, as what its flags say may be of the sheet they name.
	type flagged struct {
		at   int
		name string
		cut  int
	}
	var later []flagged
	for i := 0; i < len(pos); i++ {
		w := pos[i]
		var f *pflag.Flag
		cut := -1
		switch {
		case w == "--":
			words = append(words, pos[i+1:]...)
			i = len(pos)
			continue
		case strings.HasPrefix(w, "--"):
			n, _, has := strings.Cut(w[2:], "=")
			if f = fs.Lookup(n); f != nil && has {
				cut = len(n) + 3
			}
		case strings.HasPrefix(w, "-") && len(w) == 2:
			f = fs.ShorthandLookup(w[1:])
		}
		if f == nil {
			words = append(words, w)
			continue
		}
		if _, ok := g.flag(f.Name); !ok {
			return nil, fmt.Errorf("%s --%s: which cells it is about cannot be told", name, f.Name)
		}
		flags = append(flags, w)
		switch {
		case cut >= 0:
			later = append(later, flagged{len(flags) - 1, f.Name, cut})
		case f.NoOptDefVal == "" && i+1 < len(pos):
			i++
			flags = append(flags, pos[i])
			later = append(later, flagged{len(flags) - 1, f.Name, 0})
		}
	}
	if len(words) > 0 && name != "diff" && isWorkbookPath(words[0]) && !strings.Contains(words[0], "!") {
		words = words[1:] // the file, written out of habit
	}
	if name == "filter" && len(words) == len(l.took) { // all are conditions, or there are none
		words = slices.Insert(words, 0, grid.QuoteSheet(l.ownSheet()))
	}
	kind := func(i int) wordKind {
		switch {
		case len(g.words) == 0:
			return isPlain
		case g.pairs:
			return g.words[i%len(g.words)]
		}
		return g.words[min(i, len(g.words)-1)]
	}
	for i, w := range words {
		if k := kind(i); k == isCells || k == isBlock || k == isSpot {
			words[i] = l.inFull(name, w, sheet)
		}
		if i == 0 {
			sheet, _, _ = analyze.Resolve(l.was, words[0])
		}
	}
	if len(words) == 0 && len(g.words) > 0 && slices.Contains([]string{"write", "read", "peek", "render", "view", "chart list"}, name) {
		// The first sheet, or the one that is shown: another may be now.
		if a, b := l.was.FirstVisible(), l.now.FirstVisible(); a == nil || b == nil || name == "write" || !strings.EqualFold(a.Name, b.Name) {
			return nil, fmt.Errorf("%s: it does not say which sheet it is about", name)
		}
	}
	if name == "chart set" && len(words) > 0 { // cells without a sheet are of the one it reads
		if at, r, known, err := l.parse(words[0]); err == nil && known && r != nil {
			sheet = chartHome(l.was, at, grid.CellName(r.R1, r.C1))
		}
	}
	mine, texts := l.about(name, words, kind, flags, step.Input)
	source := -1 // the flag that holds a list's formula
	for _, f := range later {
		k, _ := g.flag(f.name)
		if k == isBlock || k == isDrawn {
			for _, ref := range strings.Split(flags[f.at][f.cut:], ",") {
				if _, err := l.key(ref); k == isDrawn && err == nil {
					continue
				}
				if _, r, known, err := l.parse(l.on(ref, sheet)); err == nil && known && r != nil && r.R2 < grid.MaxRows && r.C2 < grid.MaxCols {
					mine, texts = append(mine, block{l.sheetOf(ref, sheet), *r}), append(texts, nil)
				}
			}
		}
	}
	if err := l.apartFrom(name, mine, texts); err != nil {
		return nil, err
	}
	if err := l.reported(mine); err != nil {
		return nil, err
	}
	l.by.looks = slices.Contains([]string{"style", "cond", "validate", "fmt", "chart add", "chart set", "name", "table add"}, name)
	broad, err := l.broadly(mine, texts)
	if err != nil {
		return nil, err
	}
	if broad {
		l.narrow, l.Lead = l.Lead, l.Broad()
	}
	for _, f := range later {
		k, _ := g.flag(f.name)
		if k == isText {
			source = f.at
			if f.cut > 0 { // apart, as the others
				flags = slices.Insert(flags, f.at+1, flags[f.at][f.cut:])
				flags[f.at], source = "--"+f.name, f.at+1
			}
			continue
		}
		v, err := l.word(k, flags[f.at][f.cut:], sheet, words)
		if err != nil {
			return nil, fmt.Errorf("--%s: %w", f.name, err)
		}
		flags[f.at] = flags[f.at][:f.cut] + v
	}
	if name == "query" && slices.ContainsFunc(words, func(w string) bool {
		return strings.Contains(strings.ToLower(w), "_row") || strings.Contains(strings.ToLower(w), "rowid")
	}) {
		return nil, errors.New("query: it goes by the numbers of rows (_row), which are others now")
	}
	if name == "sheet copy" && slices.ContainsFunc(later, func(f flagged) bool { return f.name == "from" }) {
		return []HeldStep{step}, nil // a sheet of another workbook
	}
	if name == "name" && slices.ContainsFunc(flags, func(f string) bool { return f == "--rename" || f == "--delete" || f == "--list" }) {
		return []HeldStep{step}, nil // names, not cells
	}

	// The cells it is about, each lot with the words for it.
	made := func(ws []string, in []byte) HeldStep {
		s := step
		s.Args = append(strings.Fields(name), flags...)
		if slices.ContainsFunc(ws, func(w string) bool { return strings.HasPrefix(w, "-") && !negativeNumber.MatchString(w) }) {
			s.Args = append(s.Args, "--")
		}
		s.Args = append(s.Args, ws...)
		s.Input = in
		return s
	}
	switch {
	case name == "set":
		out := []string{}
		dropped := false
		for i := 0; i+1 < len(words); i += 2 {
			if len(words) > 3 && l.wentWithRow(words[i]) {
				dropped = true // as of a block written
				continue
			}
			said := said{texts: []phrase{{words[i+1]}}}
			if w := words[i+1]; len(w) > 1 && w[0] == '=' && !slices.Contains(flags, "--raw") {
				said.texts = []phrase{{"=", w[1:], ""}}
			}
			lots, err := l.cells(words[i], said)
			if err != nil {
				return nil, err
			}
			for _, x := range lots {
				out = append(out, x.to, x.words[0].String())
			}
		}
		if dropped && len(out) == 0 {
			return nil, gone(words[0])
		}
		if len(words)%2 == 1 {
			out = append(out, words[len(words)-1])
		}
		return []HeldStep{made(out, step.Input)}, nil
	case name == "copy" && len(words) == 2:
		formulas := !slices.ContainsFunc(flags, func(f string) bool {
			return slices.Contains([]string{"--values", "--format", "--borders", "--look", "--rules"}, f)
		})
		lots, err := l.pasted(words[0], words[1], sheet, formulas)
		if err != nil {
			return nil, err
		}
		var out []HeldStep
		for _, x := range lots {
			out = append(out, made([]string{x.words[0].String(), x.to}, step.Input))
		}
		return out, nil
	case name == "move" && len(words) == 2:
		if err := l.whole(words[0], sheet); err != nil {
			return nil, err
		}
		to := l.on(words[1], sheet)
		if _, a, _, err := l.parse(l.on(words[0], "")); err == nil && a != nil {
			if on, b, known, err := l.parse(to); err == nil && known && b != nil && a.R2 < grid.MaxRows && a.C2 < grid.MaxCols {
				b.R2, b.C2 = min(b.R1+a.Rows()-1, grid.MaxRows), min(b.C1+a.Cols()-1, grid.MaxCols)
				to = grid.QuoteSheet(on) + "!" + asRange(*b) // all it lands on
			}
		}
		if err := l.whole(to, ""); err != nil {
			return nil, err
		}
	case name == "replace" && slices.Contains(flags, "--formulas") && len(words) > 1 && (slices.Contains(flags, "--regex") || cellsNamed.MatchString(words[0]+" "+words[1])):
		return nil, fmt.Errorf("replace --formulas: %q finds formulas by the cells they name, which stand elsewhere now", words[0])
	case name == "replace" && slices.ContainsFunc(flags, func(f string) bool { return strings.HasPrefix(f, "--limit") }):
		return nil, errors.New("replace --limit: it takes the first cells it finds, and others may stand first now")
	case name == "replace" && len(words) == 3:
		lots, err := l.cells(words[2], said{})
		if err != nil {
			return nil, err
		}
		if len(lots) > maxLots {
			return nil, apart(words[2], lots)
		}
		var out []HeldStep
		for _, x := range lots {
			out = append(out, made([]string{words[0], words[1], x.to}, step.Input))
		}
		return out, nil
	case name == "fill" && len(words) > 0:
		ws, err := l.filled(words)
		if err != nil {
			return nil, err
		}
		return []HeldStep{made(ws, step.Input)}, nil
	case (name == "rows insert" || name == "cols insert") && len(words) == 1 && !strings.Contains(words[0], "["):
		to, err := l.before(words[0], name == "cols insert")
		if err != nil {
			return nil, err
		}
		return []HeldStep{made([]string{to}, step.Input)}, nil
	case name == "cols insert" && len(words) == 2 && strings.HasPrefix(words[1], "="):
		f, err := l.column(words[0], words[1][1:])
		if err != nil {
			return nil, err
		}
		to, err := l.block(words[0])
		if err != nil {
			return nil, err
		}
		return []HeldStep{made([]string{to, "=" + f}, step.Input)}, nil
	case name == "write" && len(words) > 0:
		below := slices.Contains(flags, "--append")
		in, rows, err := l.rows(step, words[0], below)
		if err != nil {
			return nil, err
		}
		if !below && rows != nil && !strings.Contains(words[0], "[") {
			lots, err := l.written(words[0], rows)
			if err != nil {
				return nil, err
			}
			if err := l.dropped(words[0], len(rows), rows, lots); err != nil {
				return nil, err
			}
			if n := 0; len(lots) > 0 {
				for _, x := range lots {
					n += x.from.Rows() * x.from.Cols()
				}
				home := lots[0].from
				for _, x := range lots {
					home = home.Union(x.from)
				}
				wide := 1
				for _, row := range rows {
					wide = max(wide, len(row))
				}
				if len(lots) > 1 || n < len(rows)*wide { // its rows came apart: each lot of them by itself
					for _, x := range lots { // but not its columns, as where a part was written over cells pasted there
						if x.on != lots[0].on || x.at.C1-x.from.C1 != lots[0].at.C1-lots[0].from.C1 && x.from.R1 != lots[0].from.R1 && x.from.C1 <= lots[0].from.C2 && x.from.C2 >= lots[0].from.C1 {
							return nil, apart(words[0], lots)
						}
					}
					if slices.Contains(flags, "--clear") {
						return nil, apart(words[0], lots)
					}
					first, err := l.first(words[0])
					if err != nil {
						return nil, err
					}
					parts := inOrder(lots, rows, first)
					if len(parts) > maxLots {
						return nil, apart(words[0], lots)
					}
					flags = append(flags, "--from=csv")
					var out []HeldStep
					for _, x := range parts {
						var part bytes.Buffer
						w := csv.NewWriter(&part)
						if err := w.WriteAll(x.rows); err != nil {
							return nil, err
						}
						out = append(out, made([]string{grid.FormatRef(x.on, grid.Range{R1: x.at.R1, C1: x.at.C1, R2: x.at.R1, C2: x.at.C1})}, part.Bytes()))
					}
					return out, nil
				}
			}
		}
		to, err := l.block(words[0])
		if err != nil {
			return nil, err
		}
		return []HeldStep{made([]string{to}, in)}, nil
	case len(words) > 0 && kind(0) == isCells:
		said := said{}
		switch name {
		case "cond", "validate":
			// A rule goes on over rows put in, as Excel has it.
			said, said.rule = saidBy(name, words[1:]), true
			if source >= 0 {
				said.texts = append(said.texts, wholeFormula(flags[source]))
			}
		default:
			for i, w := range words[1:] {
				if w, err = l.word(kind(i+1), w, sheet, words); err != nil {
					return nil, err
				}
				said.texts = append(said.texts, phrase{w})
			}
		}
		lots, err := l.cells(words[0], said)
		if err != nil {
			return nil, err
		}
		if len(lots) > maxLots {
			return nil, apart(words[0], lots)
		}
		if strings.HasSuffix(name, " delete") { // from the end, so that each still stands where it is said to
			slices.Reverse(lots)
		}
		var out []HeldStep
		for _, x := range lots {
			ws := []string{x.to}
			for _, w := range x.words {
				ws = append(ws, w.String())
			}
			if source >= 0 {
				flags = slices.Clone(flags)
				flags[source], ws = ws[len(ws)-1], ws[:len(ws)-1]
			}
			out = append(out, made(ws, step.Input))
		}
		return out, nil
	}
	ws := make([]string, len(words))
	for i, w := range words {
		if ws[i], err = l.word(kind(i), w, sheet, words); err != nil {
			return nil, err
		}
		if kind(i) == isBlock && slices.Contains([]string{"sort", "name", "table add", "table resize", "chart add", "filter"}, name) {
			if err := l.edged(w, ws[i]); err != nil {
				return nil, err
			}
		}
	}
	return []HeldStep{made(ws, step.Input)}, nil
}

// maxLots is how many commands one becomes at most.
const maxLots = 200

// A lot is cells that stayed together: where they are now, and the first of
// them as it was, for the formulas that go with it.
type lot struct {
	to   string
	home xlsx.CellAt
	from grid.Range // as they were; Row 0 of home: not known
	at   grid.Range
	on   string
	// words are those said of them, led.
	words []phrase
}

// name writes where the cells are.
func (x *lot) name() {
	x.to = grid.QuoteSheet(x.on) + "!" + asRange(x.at)
	if x.at.Rows() == 1 && x.at.Cols() == 1 {
		x.to = grid.FormatRef(x.on, x.at)
	}
}

// A phrase is a word of a command taken apart: every second piece of it is a
// formula, without its =, written for the first of the cells it is about.
type phrase []string

func (p phrase) String() string { return strings.Join(p, "") }

// from tells whether p is what q is so many rows and columns further on.
func (p phrase) from(q phrase, dr, dc int) bool {
	if len(p) != len(q) {
		return false
	}
	for i := range p {
		if i%2 == 0 && p[i] != q[i] || i%2 == 1 && p[i] != formula.Unmarked(formula.Shift(q[i], dr, dc)) {
			return false
		}
	}
	return true
}

// said is what a command says of its cells.
type said struct {
	texts []phrase
	rule  bool // a rule, that rows put in within its cells come under too
	whole bool // it judges all of its cells together: the top 10
}

// apart is the refusal of a command whose cells are in too many places.
func apart(ref string, lots []lot) error {
	return fmt.Errorf("%s stands in %d places now", ref, len(lots))
}

// cells gives where the cells of a command are now, with what is said of them
// there: as few lots as say the same.
func (l leader) cells(ref string, of said) ([]lot, error) {
	reads, moves := false, false
	for _, p := range of.texts {
		for i := 1; i < len(p); i += 2 {
			reads = true
			moves = moves || formula.HasRelativeRefs(p[i]) || formula.HasRowPlaceholder(p[i])
		}
	}
	if moves && strings.Contains(ref, "[") { // the cells themselves: each has its own formula
		sheet, r, err := analyze.Resolve(l.was, ref)
		if err != nil || r == nil {
			return nil, fmt.Errorf("%s: which cells those are cannot be told", ref)
		}
		ref = grid.QuoteSheet(sheet) + "!" + asRange(*r)
	}
	lots, err := l.lots(ref)
	if err != nil {
		return nil, err
	}
	block := ""
	if of.rule && len(lots) > 1 {
		if to, err := l.block(ref); err == nil && l.covers(to, lots) {
			block = to
		}
	}
	if !reads {
		for k := range lots {
			lots[k].words = of.texts
		}
		if block != "" {
			return []lot{{to: block, words: of.texts}}, nil
		}
		if lots = together(lots); of.whole && len(lots) > 1 {
			return nil, fmt.Errorf("%s: %s judges all of its cells together, and they stand in %d places now", ref, of.texts[0], len(lots))
		}
		return lots, nil
	}
	lead := func(p xlsx.CellAt, all grid.Range) ([]phrase, error) {
		out := make([]phrase, len(of.texts))
		for k, text := range of.texts {
			out[k] = slices.Clone(text)
			for i := 1; i < len(text); i += 2 {
				var err error
				if out[k][i], err = l.formula(text[i], all, p); err != nil {
					return nil, err
				}
				if of.rule || p.Row == 0 {
					continue
				}
				if err := l.Spread(text[i], p); err != nil {
					return nil, fmt.Errorf("=%s %w", text[i], err)
				}
			}
		}
		return out, nil
	}
	if lots[0].on == "" { // a sheet, or cells by a table's name: what is read is fixed, or stays
		words, err := lead(xlsx.CellAt{Sheet: lots[0].home.Sheet}, grid.Range{})
		if lots[0].home.Row > 0 { // of a sheet it makes
			words, err = lead(lots[0].home, lots[0].from)
		} else if err == nil && moves && !slices.EqualFunc(words, of.texts, func(a, b phrase) bool { return slices.Equal(a, b) }) {
			err = fmt.Errorf("%s: what the formula reads for each of its cells cannot be told", ref)
		}
		lots[0].words = words
		return lots, err
	}
	all := lots[0].from
	for _, x := range lots {
		all = all.Union(x.from)
	}
	if _, r, _, err := l.parse(ref); err == nil && r != nil {
		all = *r // those that are gone too
	}
	var out []lot
	for _, x := range lots {
		rows, cols := x.at.Rows(), x.at.Cols()
		if rows == grid.MaxRows {
			rows = 1
		}
		if cols == grid.MaxCols {
			cols = 1
		}
		if !moves {
			rows, cols = 1, 1 // the same for all of them
		}
		led := make([][]phrase, rows*cols)
		same := true
		for i := range rows {
			for j := range cols {
				words, err := lead(xlsx.CellAt{Sheet: x.home.Sheet, Row: x.from.R1 + i, Col: x.from.C1 + j}, all)
				if err != nil {
					return nil, err
				}
				led[i*cols+j] = words
				same = same && alike(led[0], words, i, j)
			}
		}
		if same {
			x.words = led[0]
			out = append(out, x)
			continue
		}
		for i := range rows {
			for j := range cols {
				y := x
				y.at = grid.Range{R1: x.at.R1 + i, C1: x.at.C1 + j, R2: x.at.R1 + i, C2: x.at.C1 + j}
				y.words = led[i*cols+j]
				y.name()
				out = append(out, y)
			}
		}
	}
	if block != "" && len(out) == len(lots) {
		same := true
		for _, x := range out {
			same = same && alike(out[0].words, x.words, x.at.R1-out[0].at.R1, x.at.C1-out[0].at.C1)
		}
		if same {
			return []lot{{to: block, words: out[0].words}}, nil
		}
	}
	return together(out), nil
}

func alike(first, words []phrase, dr, dc int) bool {
	return slices.EqualFunc(words, first, func(a, b phrase) bool { return a.from(b, dr, dc) })
}

// together joins lots that stand beside or below each other now and say the
// same, as a range filled does: rows that a sort had spread, in their order again.
func together(lots []lot) []lot {
	if len(lots) < 2 || lots[0].on == "" {
		return lots
	}
	join := func(order func(a, b lot) int, next func(l, x *lot) bool) {
		slices.SortStableFunc(lots, order)
		out := lots[:1]
		for _, x := range lots[1:] {
			l := &out[len(out)-1]
			if l.on == x.on && next(l, &x) && alike(l.words, x.words, x.at.R1-l.at.R1, x.at.C1-l.at.C1) {
				l.at.R2, l.at.C2 = x.at.R2, x.at.C2
				l.name()
				continue
			}
			out = append(out, x)
		}
		lots = out
	}
	across := func(l, x *lot) bool { return l.at.R1 == x.at.R1 && l.at.R2 == x.at.R2 && l.at.C2+1 == x.at.C1 }
	byRow := func(a, b lot) int {
		return cmp.Or(strings.Compare(a.on, b.on), a.at.R1-b.at.R1, a.at.R2-b.at.R2, a.at.C1-b.at.C1)
	}
	join(byRow, across)
	join(func(a, b lot) int {
		return cmp.Or(strings.Compare(a.on, b.on), a.at.C1-b.at.C1, a.at.C2-b.at.C2, a.at.R1-b.at.R1)
	}, func(l, x *lot) bool {
		return l.at.C1 == x.at.C1 && l.at.C2 == x.at.C2 && l.at.R2+1 == x.at.R1 && x.at.R2 < grid.MaxRows
	})
	join(byRow, across)
	return lots
}

// inFull writes cells given without their sheet with it: that of the command's first
// word, or the first there was, as the command took them. Another may be first now.
func (l leader) inFull(name, ref, sheet string) string {
	if strings.ContainsAny(ref, "![") || name == "set" {
		sheet = ""
	}
	if strings.HasPrefix(name, "rows ") || strings.HasPrefix(name, "cols ") {
		if on, from, to, err := lineSpec(l.was, ref, name[0] == 'c'); err == nil && !strings.Contains(ref, "[") {
			r := grid.Range{R1: from, C1: 1, R2: to, C2: grid.MaxCols}
			if name[0] == 'c' {
				r = grid.Range{R1: 1, C1: from, R2: grid.MaxRows, C2: to}
			}
			return grid.QuoteSheet(on) + "!" + asRange(r)
		}
	}
	if strings.ContainsAny(ref, "![") || l.isSheet(ref) {
		return ref
	}
	if p, err := grid.ParseRef(ref, l.isSheet); err != nil || p.Range == nil {
		return ref
	}
	return l.on(ref, cmp.Or(sheet, l.ownSheet()))
}

// on writes a place of a command in full: of the sheet it names, where the
// word itself names none.
func (l leader) on(ref, sheet string) string {
	if sheet != "" && !strings.ContainsAny(ref, "![") && !l.isSheet(ref) {
		return grid.QuoteSheet(sheet) + "!" + ref
	}
	return ref
}

// before leads the lines before which others are put in: the first of them says
// where, and how many there are how many to put in.
func (l leader) before(ref string, cols bool) (string, error) {
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known || r == nil {
		return ref, err
	}
	n := r.Rows()
	at := grid.Range{R1: r.R1, C1: 1, R2: r.R1, C2: grid.MaxCols}
	if cols {
		n = r.Cols()
		at = grid.Range{R1: 1, C1: r.C1, R2: grid.MaxRows, C2: r.C1}
	}
	if !cols {
		if err := l.across(sheet, grid.Range{R1: r.R1, C1: 1, R2: r.R1, C2: grid.MaxCols}); err != nil {
			return "", err
		}
	}
	to, err := l.block(grid.QuoteSheet(sheet) + "!" + asRange(at))
	if err != nil {
		return "", err
	}
	now, err := grid.ParseRef(to, func(string) bool { return false })
	if err != nil || now.Range == nil {
		return "", fmt.Errorf("%s: where that is now cannot be told", ref)
	}
	at = *now.Range
	if cols {
		at.C2 = at.C1 + n - 1
	} else {
		at.R2 = at.R1 + n - 1
	}
	return to[:strings.LastIndexByte(to, '!')+1] + asRange(at), nil
}

// whole tells what is wrong when cells that a command cuts did not stay
// together, as they were.
func (l leader) whole(ref, sheet string) error {
	ref = l.on(ref, sheet)
	if strings.Contains(ref, "[") {
		return nil
	}
	_, r, known, err := l.parse(ref)
	if err != nil || !known || r == nil {
		return err
	}
	lots, err := l.lots(ref)
	if err != nil {
		return err
	}
	n := 0
	for _, x := range lots {
		n += x.at.Rows() * x.at.Cols()
	}
	if n < r.Rows()*r.Cols() {
		return fmt.Errorf("some rows or columns of %s are not there any more", ref)
	}
	if len(lots) > 1 || lots[0].at.Rows() != r.Rows() || lots[0].at.Cols() != r.Cols() {
		return fmt.Errorf("%s did not stay together", ref)
	}
	return nil
}

// pasted leads a copy: each cell pasted into, with the one it is a copy of,
// which is the word said of it.
func (l leader) pasted(from, to, sheet string, formulas bool) ([]lot, error) {
	from, to = l.on(from, ""), l.on(to, sheet)
	blocks := func() ([]lot, error) {
		if err := l.whole(from, ""); err != nil {
			return nil, err
		}
		if err := l.whole(to, ""); err != nil {
			return nil, err
		}
		a, err := l.block(from)
		if err != nil {
			return nil, err
		}
		b, err := l.block(to)
		return []lot{{to: b, words: []phrase{{a}}}}, err
	}
	if strings.Contains(from+to, "[") {
		return blocks()
	}
	src, a, known, err := l.parse(from)
	if err != nil || !known || a == nil || a.R2 == grid.MaxRows || a.C2 == grid.MaxCols {
		if err != nil {
			return nil, err
		}
		return blocks()
	}
	dst, b, known, err := l.parse(to)
	if err != nil {
		return nil, err
	}
	if b == nil {
		b = &grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
	}
	if !known || b.R2 == grid.MaxRows || b.C2 == grid.MaxCols {
		return blocks()
	}
	at := *b
	if at.Rows() == 1 && at.Cols() == 1 {
		at.R2, at.C2 = at.R1+a.Rows()-1, at.C1+a.Cols()-1
	}
	one := a.Rows() == 1 && a.Cols() == 1
	if !one && (at.Rows() != a.Rows() || at.Cols() != a.Cols()) {
		return blocks() // pasted several times over
	}
	if at.Rows()*at.Cols() > 200_000 {
		return blocks()
	}
	for i := range at.Rows() {
		for j := range at.Cols() {
			if !formulas {
				break
			}
			p := xlsx.CellAt{Sheet: src, Row: a.R1, Col: a.C1}
			if !one {
				p.Row, p.Col = p.Row+i, p.Col+j
			}
			if err := l.copied(p, xlsx.CellAt{Sheet: dst, Row: at.R1 + i, Col: at.C1 + j}, at); err != nil {
				return nil, err
			}
		}
	}
	if one {
		p, ok := l.Place(xlsx.CellAt{Sheet: src, Row: a.R1, Col: a.C1})
		if !ok {
			return nil, gone(from)
		}
		return l.cells(grid.QuoteSheet(dst)+"!"+asRange(at), said{texts: []phrase{{grid.FormatRef(p.Sheet, grid.Range{R1: p.Row, C1: p.Col, R2: p.Row, C2: p.Col})}}})
	}
	var lots []lot
	for i := range at.Rows() {
		for j := range at.Cols() {
			q, ok := l.Place(xlsx.CellAt{Sheet: dst, Row: at.R1 + i, Col: at.C1 + j})
			if !ok {
				continue
			}
			p, ok := l.Place(xlsx.CellAt{Sheet: src, Row: a.R1 + i, Col: a.C1 + j})
			if !ok {
				return nil, gone(grid.FormatRef(src, grid.Range{R1: a.R1 + i, C1: a.C1 + j, R2: a.R1 + i, C2: a.C1 + j}))
			}
			x := lot{on: q.Sheet, at: grid.Range{R1: q.Row, C1: q.Col, R2: q.Row, C2: q.Col}}
			x.words = []phrase{{grid.QuoteSheet(p.Sheet) + "!", grid.CellName(p.Row, p.Col), ""}}
			x.from = grid.Range{R1: p.Row, C1: p.Col, R2: p.Row, C2: p.Col} // here: where it is copied from now
			lots = append(lots, x)
		}
	}
	if len(lots) == 0 {
		return nil, gone(to)
	}
	for i := range at.Rows() {
		row := at.R1 + i
		if _, ok := l.Place(xlsx.CellAt{Sheet: dst, Row: row}); !ok && l.says(src, grid.Range{R1: a.R1 + i, C1: a.C1, R2: a.R1 + i, C2: a.C2}) && l.blank(dst, grid.Range{R1: row, C1: 1, R2: row, C2: grid.MaxCols}) {
			return nil, lostRow(dst, row)
		}
	}
	lots = together(lots)
	if len(lots) > maxLots {
		return nil, apart(to, lots)
	}
	for k := range lots {
		x := &lots[k]
		r := x.from
		r.R2, r.C2 = r.R1+x.at.Rows()-1, r.C1+x.at.Cols()-1
		x.from = r
		x.words = []phrase{{x.words[0][0] + asRange(r)}}
		x.to = grid.FormatRef(x.on, grid.Range{R1: x.at.R1, C1: x.at.C1, R2: x.at.R1, C2: x.at.C1})
	}
	for i, x := range lots { // one may not paste over what a later one copies
		for _, y := range lots[i+1:] {
			if strings.EqualFold(src, dst) && x.at.R1 <= y.from.R2 && y.from.R1 <= x.at.R2 && x.at.C1 <= y.from.C2 && y.from.C1 <= x.at.C2 {
				return nil, apart(from, lots)
			}
		}
	}
	return lots, nil
}

// copied tells what is wrong when a copy of p in q, one of the cells of that are
// pasted together, breaks there though it did not: what it read is gone, or the
// two stand otherwise from each other. Else the same copy is what was asked for.
func (l leader) copied(p, q xlsx.CellAt, of grid.Range) error {
	sh := l.was.Sheet(p.Sheet)
	if sh == nil {
		return nil
	}
	x := sh.At(p.Row, p.Col)
	if x == nil || x.Formula == "" || !formula.HasRefs(x.Formula) {
		return nil
	}
	to, ok := l.Place(q)
	from, there := l.Place(p)
	if !ok || !there { // gone; or not there to copy, which the copy says
		return nil
	}
	f := formula.Shift(strings.TrimPrefix(x.Formula, "="), q.Row-p.Row, q.Col-p.Col)
	want, err := l.own(f, of, q)
	if err != nil {
		return fmt.Errorf("the copy of %s in %s: %w", grid.CellName(p.Row, p.Col), grid.CellName(q.Row, q.Col), err)
	}
	if now := l.now.Sheet(from.Sheet); now != nil {
		y := now.At(from.Row, from.Col)
		if y == nil || !strings.EqualFold(formula.Unmarked(formula.Shift(strings.TrimPrefix(y.Formula, "="), to.Row-from.Row, to.Col-from.Col)), formula.Unmarked(want)) {
			return fmt.Errorf("the copy of %s in %s would read other cells now", grid.CellName(p.Row, p.Col), grid.CellName(q.Row, q.Col))
		}
	}
	return nil
}

// column leads the formula a new column of an Excel table is filled with: it is
// written for the table's first row.
func (l leader) column(ref, f string) (string, error) {
	i := strings.IndexByte(ref, '[')
	if i < 0 || !formula.HasRefs(f) && !formula.HasRowPlaceholder(f) {
		return l.formula(f, grid.Range{}, xlsx.CellAt{})
	}
	sheet, r, err := analyze.Resolve(l.was, ref[:i]+"[#Data]")
	if err != nil || r == nil {
		return "", fmt.Errorf("%s: which cells it is filled down cannot be told", ref)
	}
	r.C1 = r.C2
	lots, err := l.cells(grid.QuoteSheet(sheet)+"!"+asRange(*r), said{texts: []phrase{{"", f, ""}}, rule: true})
	if err != nil {
		return "", err
	}
	if len(lots) > 1 {
		return "", fmt.Errorf("=%s does not say the same for all rows of %s now", f, ref[:i])
	}
	return lots[0].words[0].String(), nil
}

// ordered are rows of a write that stand below each other now.
type ordered struct {
	on   string
	at   grid.Range
	rows [][]string
}

// inOrder gives the rows of a write in the order they stand in now. first is
// the cell the first of them was written from.
func inOrder(lots []lot, rows [][]string, first grid.Range) []ordered {
	var out []ordered
	for _, x := range lots {
		for r := x.from.R1; r <= x.from.R2; r++ {
			cells := make([]string, x.from.Cols())
			for c := range cells {
				if i := x.from.C1 - first.C1 + c; i < len(rows[r-first.R1]) {
					cells[c] = rows[r-first.R1][i]
				}
			}
			at := x.at
			at.R1 += r - x.from.R1
			at.R2 = at.R1
			out = append(out, ordered{x.on, at, [][]string{cells}})
		}
	}
	slices.SortStableFunc(out, func(a, b ordered) int {
		return cmp.Or(strings.Compare(a.on, b.on), a.at.C1-b.at.C1, a.at.C2-b.at.C2, a.at.R1-b.at.R1)
	})
	parts := out[:1]
	for _, x := range out[1:] {
		l := &parts[len(parts)-1]
		if l.on == x.on && l.at.C1 == x.at.C1 && l.at.C2 == x.at.C2 && l.at.R2+1 == x.at.R1 {
			l.at.R2, l.rows = x.at.R2, append(l.rows, x.rows...)
			continue
		}
		parts = append(parts, x)
	}
	return parts
}

// first is the cell a write begins at.
func (l leader) first(ref string) (grid.Range, error) {
	_, r, _, err := l.parse(ref)
	if err != nil || r == nil {
		return grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}, err
	}
	return *r, nil
}

// saidBy tells which parts of a cond's or a validate's words are formulas, as
// they read them.
func saidBy(name string, ws []string) said {
	out := said{texts: make([]phrase, len(ws))}
	for i, w := range ws {
		out.texts[i] = phrase{w}
	}
	if len(ws) == 0 {
		return out
	}
	// The words the condition is made of, and where they are.
	type token struct {
		word, from, to int
		text           string
	}
	var ts []token
	split := func(i int, w string) {
		for at := 0; at < len(w); {
			if w[at] == ' ' || w[at] == '\t' {
				at++
				continue
			}
			end := at
			for end < len(w) && w[end] != ' ' && w[end] != '\t' {
				end++
			}
			ts = append(ts, token{i, at, end, w[at:end]})
			at = end
		}
	}
	for i, w := range ws {
		if t := strings.TrimSpace(w); i == 0 && name == "cond" && (strings.ContainsAny(t, " \t") && !strings.HasPrefix(t, "=") || strings.HasPrefix(t, "= ")) {
			split(i, w)
			continue
		}
		ts = append(ts, token{i, 0, len(w), w})
	}
	// An operator and its value in one: ">=B2" compares with a text, ">==B2" with a cell.
	op := func(w string) string {
		for _, op := range []string{"<=", ">=", "<>", "!=", "==", "<", ">", "="} {
			if strings.HasPrefix(w, op) {
				return op
			}
		}
		return ""
	}
	glued := func(k int) {
		t := ts[k]
		if o := op(t.text); o != "" && len(t.text) > len(o) {
			rest := t
			rest.from += len(o)
			rest.text = t.text[len(o):]
			ts = slices.Insert(ts, k+1, rest)
			ts[k].to, ts[k].text = t.from+len(o), o
		}
	}
	formulaAt := func(k int, bare bool) { // bare: a formula without its = too
		if k >= len(ts) {
			return
		}
		t := ts[k]
		body := strings.TrimLeft(t.text, " ")
		from := t.from + len(t.text) - len(body)
		switch {
		case strings.HasPrefix(body, "="):
			from++
		case !bare:
			return
		}
		if from < t.to {
			w := ws[t.word]
			p := out.texts[t.word]
			// What is before it in the word may hold a formula already: between =B2 and =C2.
			done := len(w) - len(p[len(p)-1])
			last := p[len(p)-1]
			out.texts[t.word] = append(slices.Clone(p[:len(p)-1]), last[:from-done], w[from:t.to], w[t.to:])
		}
	}
	word := func(k int) string {
		if k < len(ts) {
			return strings.ToLower(strings.TrimSpace(ts[k].text))
		}
		return ""
	}
	value := func(k int) { // what is compared with, from the k-th word on
		switch {
		case word(k) == "between":
			formulaAt(k+1, false)
			formulaAt(k+3, false)
		case word(k) == "not" && word(k+1) == "between":
			formulaAt(k+2, false)
			formulaAt(k+4, false)
		case op(word(k)) != "":
			glued(k)
			formulaAt(k+1, false)
		}
	}
	first := word(0)
	if name == "validate" {
		switch first {
		case "list":
			if len(ws) == 2 {
				formulaAt(1, !strings.HasPrefix(ws[1], "=") && !strings.Contains(ws[1], ",") && (strings.Contains(ws[1], "!") || isRange(ws[1])))
			}
		case "formula", "custom":
			formulaAt(1, true)
		default:
			value(1)
		}
		return out
	}
	switch {
	case first == "formula":
		formulaAt(1, true)
	case strings.HasPrefix(first, "=") && !strings.HasPrefix(first, "==") && first != "=":
		formulaAt(0, false)
	case first == "value":
		value(1)
	case slices.Contains([]string{"top", "bottom", "above", "below", "duplicates", "duplicate", "unique", "scale", "bars", "bar", "databars", "icons"}, first):
		out.whole = true
	default:
		value(0)
	}
	return out
}

func isRange(s string) bool {
	_, err := grid.ParseRange(strings.ReplaceAll(s, "$", ""))
	return err == nil && strings.Contains(s, ":")
}

// wholeFormula is a word that is one, with its = or without.
func wholeFormula(w string) phrase {
	f := strings.TrimPrefix(w, "=")
	return phrase{w[:len(w)-len(f)], f, ""}
}

func gone(ref string) error { return fmt.Errorf("%s is not there any more", ref) }

// ownSheet is the sheet a word is of that names none.
func (l leader) ownSheet() string {
	if s := l.was.FirstVisible(); s != nil {
		return s.Name
	}
	return ""
}

// sheetOf is the sheet a word is of: the one it names, or the command's.
func (l leader) sheetOf(ref, sheet string) string {
	on, _, _, _ := l.parse(l.on(ref, sheet))
	return on
}

func (l leader) isSheet(n string) bool { return l.was.Sheet(n) != nil }

// table leads a table reference: its columns go by name, so only the sheet it
// may be named by can be another.
func (l leader) table(ref string) (string, error) {
	i := strings.IndexByte(ref, '[')
	if i < 0 {
		return ref, nil
	}
	name := strings.Trim(ref[:i], "'")
	if !l.isSheet(name) {
		return ref, nil
	}
	to, ok := l.Place(xlsx.CellAt{Sheet: name})
	if !ok {
		return "", gone(ref)
	}
	if to.Sheet == name {
		return ref, nil
	}
	return to.Sheet + ref[i:], nil
}

// parse reads a reference of a command; r is nil for a sheet alone. known is
// false for a sheet that is not there: a command may make it.
func (l leader) parse(ref string) (sheet string, r *grid.Range, known bool, err error) {
	p, err := grid.ParseRef(ref, l.isSheet)
	if err != nil {
		// rows and cols take a line by its number or letter alone: Costs!5.
		at := strings.LastIndexByte(ref, '!') + 1
		if p, err = grid.ParseRef(ref+":"+ref[at:], l.isSheet); err != nil {
			return "", nil, false, err
		}
	}
	if p.Sheet == "" {
		s := l.was.FirstVisible()
		if s == nil {
			return "", nil, false, nil
		}
		return s.Name, p.Range, true, nil
	}
	if s := l.was.Sheet(p.Sheet); s != nil {
		return s.Name, p.Range, true, nil
	}
	return p.Sheet, p.Range, false, nil
}

// block leads cells as a formula's range goes: grown by rows put in within it.
func (l leader) block(ref string) (string, error) {
	if strings.Contains(ref, "[") {
		return l.table(ref)
	}
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known {
		return ref, err
	}
	if r == nil {
		return l.sheet(sheet)
	}
	if r.Rows() == 1 && r.Cols() == 1 {
		to, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: r.R1, Col: r.C1})
		if !ok {
			return "", gone(ref)
		}
		return grid.FormatRef(to.Sheet, grid.Range{R1: to.Row, C1: to.Col, R2: to.Row, C2: to.Col}), nil
	}
	if r.C1 == 1 && r.C2 == grid.MaxCols && r.R2 < grid.MaxRows {
		if l.Sorted(sheet) {
			return l.among(ref)
		}
		if err := l.across(sheet, *r); err != nil {
			return "", err
		}
	}
	to, err := l.Formula(grid.QuoteSheet(sheet)+"!"+asRange(*r), xlsx.CellAt{Sheet: sheet}, grid.Range{})
	switch {
	case err != nil && l.Sorted(sheet) && r.R2 < grid.MaxRows && r.C2 < grid.MaxCols:
		return l.among(ref)
	case err != nil && strings.Contains(err.Error(), "not there"):
		return "", gone(ref)
	case err != nil:
		return "", fmt.Errorf("%s: where that is now cannot be told", ref)
	}
	return to, nil
}

// asRange writes a range as a formula does: whole columns as B:D.
func asRange(r grid.Range) string {
	switch {
	case r.R1 == 1 && r.R2 == grid.MaxRows:
		return grid.ColName(r.C1) + ":" + grid.ColName(r.C2)
	case r.C1 == 1 && r.C2 == grid.MaxCols:
		return fmt.Sprintf("%d:%d", r.R1, r.R2)
	}
	return grid.CellName(r.R1, r.C1) + ":" + grid.CellName(r.R2, r.C2)
}

func (l leader) sheet(name string) (string, error) {
	if !l.isSheet(name) {
		return name, nil
	}
	to, ok := l.Place(xlsx.CellAt{Sheet: name})
	if !ok {
		return "", gone("sheet " + name)
	}
	return to.Sheet, nil
}

// lots leads cells one by one, and gives those that stayed together.
func (l leader) lots(ref string) ([]lot, error) {
	if strings.Contains(ref, "[") {
		to, err := l.table(ref)
		if err != nil {
			return nil, err
		}
		home := xlsx.CellAt{}
		if sheet, r, err := analyze.Resolve(l.was, ref); err == nil && r != nil {
			return []lot{{to: to, home: xlsx.CellAt{Sheet: sheet}, from: *r}}, nil
		}
		return []lot{{to: to, home: home}}, nil
	}
	sheet, r, known, err := l.parse(ref)
	if err != nil {
		return nil, err
	}
	if !known {
		one := lot{to: ref, home: xlsx.CellAt{Sheet: sheet}}
		if r != nil {
			one.from, one.home.Row, one.home.Col = *r, r.R1, r.C1
		}
		return []lot{one}, nil
	}
	if r == nil {
		to, err := l.sheet(sheet)
		return []lot{{to: to, home: xlsx.CellAt{Sheet: sheet}}}, err
	}
	rows, cols := r.Rows(), r.Cols()
	wholeCols, wholeRows := r.R1 == 1 && r.R2 == grid.MaxRows, r.C1 == 1 && r.C2 == grid.MaxCols
	if wholeCols {
		rows = 1
	}
	if wholeRows {
		cols = 1
	}
	if rows*cols > 200_000 {
		return nil, fmt.Errorf("%s is too many cells to lead one by one", ref)
	}
	var done, open []lot // open: those of the row before
	for i := range rows {
		var now []lot
		for j := range cols {
			p := xlsx.CellAt{Sheet: sheet, Row: r.R1 + i, Col: r.C1 + j}
			from := grid.Range{R1: p.Row, C1: p.Col, R2: p.Row, C2: p.Col}
			if wholeCols {
				p.Row, from.R2 = 0, grid.MaxRows
			}
			if wholeRows {
				p.Col, from.C2 = 0, grid.MaxCols
			}
			to, ok := l.Place(p)
			if wholeRows && ok {
				if to, err = l.row(p, to); err != nil {
					return nil, err
				}
			}
			if !ok {
				if p.Row > 0 && p.Col > 0 && rows*cols > 1 && l.lost(p) {
					// Of a query's result that is another now: only all of it is told.
					if to, err := l.Formula(grid.QuoteSheet(sheet)+"!"+asRange(*r), xlsx.CellAt{Sheet: sheet}, grid.Range{}); err == nil && l.by.looks {
						return []lot{{to: to, home: xlsx.CellAt{Sheet: sheet}}}, nil
					}
					return nil, fmt.Errorf("%s of %s is not there any more, though its row is", grid.CellName(p.Row, p.Col), ref)
				}
				continue
			}
			at := grid.Range{R1: to.Row, C1: to.Col, R2: to.Row, C2: to.Col}
			if wholeCols {
				at.R1, at.R2 = 1, grid.MaxRows
			}
			if wholeRows {
				at.C1, at.C2 = 1, grid.MaxCols
			}
			if n := len(now); n > 0 && now[n-1].on == to.Sheet && now[n-1].at.R1 == at.R1 && now[n-1].at.C2+1 == at.C1 && now[n-1].from.C2+1 == from.C1 {
				now[n-1].at.C2, now[n-1].from.C2 = at.C2, from.C2
				continue
			}
			now = append(now, lot{on: to.Sheet, at: at, from: from})
		}
		var next []lot
		for _, x := range now {
			for k, y := range open {
				if y.on == x.on && y.from.C1 == x.from.C1 && y.from.C2 == x.from.C2 && y.at.C1 == x.at.C1 && y.from.R2+1 == x.from.R1 && y.at.R2+1 == x.at.R1 {
					y.from.R2, y.at.R2 = x.from.R2, x.at.R2
					x, open = y, append(open[:k:k], open[k+1:]...)
					break
				}
			}
			next = append(next, x)
		}
		done, open = append(done, open...), next
	}
	done = append(done, open...)
	if len(done) == 0 {
		return nil, gone(ref)
	}
	for i := range done {
		d := &done[i]
		d.name()
		d.home = xlsx.CellAt{Sheet: sheet, Row: d.from.R1, Col: d.from.C1}
	}
	return done, nil
}

// lost tells whether a cell is gone though its row and its column are not.
func (l leader) lost(p xlsx.CellAt) bool {
	_, row := l.Place(xlsx.CellAt{Sheet: p.Sheet, Row: p.Row})
	_, col := l.Place(xlsx.CellAt{Sheet: p.Sheet, Col: p.Col})
	return row && col
}

// row is where a whole row went: with its cells, when a sort took them all to
// another one.
func (l leader) row(p, to xlsx.CellAt) (xlsx.CellAt, error) {
	sh := l.was.Sheet(p.Sheet)
	if sh == nil {
		return to, nil
	}
	first, lost := true, false
	apart := fmt.Errorf("the cells of %s are not in one row any more", grid.FormatRef(p.Sheet, grid.Range{R1: p.Row, C1: 1, R2: p.Row, C2: grid.MaxCols}))
	for c := 1; c <= sh.RowLen(p.Row); c++ {
		if x := sh.At(p.Row, c); x == nil || x.IsEmpty() {
			continue
		}
		at, ok := l.Place(xlsx.CellAt{Sheet: p.Sheet, Row: p.Row, Col: c})
		if !ok {
			if _, col := l.Place(xlsx.CellAt{Sheet: p.Sheet, Col: c}); col {
				lost = true // the cell itself, not its column
			}
			continue
		}
		if !first && (at.Row != to.Row || at.Sheet != to.Sheet) {
			return to, apart
		}
		to.Row, to.Sheet, first = at.Row, at.Sheet, false
	}
	if lost && first {
		return to, gone(fmt.Sprintf("what stood in row %d of %s", p.Row, grid.QuoteSheet(p.Sheet)))
	}
	return to, nil
}

// across tells what is wrong with whole rows whose cells went elsewhere than the
// rows did, as those below a table do when it is given a header.
func (l leader) across(sheet string, r grid.Range) error {
	sh := l.was.Sheet(sheet)
	if sh == nil {
		return nil
	}
	for n := r.R1; n <= min(r.R2, sh.Used().R2); n++ {
		p := xlsx.CellAt{Sheet: sheet, Row: n}
		to, ok := l.Place(p)
		if !ok {
			continue
		}
		at, err := l.row(p, to)
		if err != nil {
			return err
		}
		if at != to {
			return fmt.Errorf("the cells of row %d of %s stand in another row now, and what is beside them does not", n, grid.QuoteSheet(sheet))
		}
	}
	return nil
}

// covers tells whether a block is the lots and what was put in between them.
func (l leader) covers(to string, lots []lot) bool {
	at := lots[0].at
	n := 0
	for _, x := range lots {
		if x.on != lots[0].on {
			return false
		}
		at = at.Union(x.at)
		n += x.at.Rows() * x.at.Cols()
	}
	was := lots[0].from
	for _, x := range lots {
		was = was.Union(x.from)
	}
	last := lots[0]
	for _, x := range lots[1:] { // in the order they were
		if x.at.R1 < last.at.R1 || x.at.R1 == last.at.R1 && x.at.C1 < last.at.C1 {
			return false
		}
		last = x
	}
	if to != grid.QuoteSheet(lots[0].on)+"!"+asRange(at) || n != was.Rows()*was.Cols() {
		return false
	}
	for k, x := range lots[1:] { // what is between them came there
		for r := lots[k].at.R2 + 1; r < x.at.R1; r++ {
			if !l.Brought(xlsx.CellAt{Sheet: x.on, Row: r, Col: x.at.C1}) {
				return false
			}
		}
	}
	return true
}

// formula leads what the cell p, one of those of, has of a formula written for
// the first of them; {r} is the row of each.
func (l leader) formula(f string, of grid.Range, p xlsx.CellAt) (string, error) {
	if !formula.HasRowPlaceholder(f) && p.Row > 0 && of.R1 > 0 {
		f = formula.Shift(f, p.Row-of.R1, p.Col-of.C1)
	}
	return l.own(f, of, p)
}

// own is formula for one that is written for the cell itself.
func (l leader) own(f string, of grid.Range, p xlsx.CellAt) (string, error) {
	own, given := f, f
	if formula.HasRowPlaceholder(f) {
		if p.Row == 0 {
			return "", fmt.Errorf("=%s: its row {r} cannot be told", f)
		}
		// A row written fixed is the cell's own all the same.
		f = strings.ReplaceAll(f, "${r", "{r")
		own = formula.FillRow(f, p.Row)
	}
	if err := l.named(own, p.Sheet); err != nil {
		return "", fmt.Errorf("=%s %w", own, err)
	}
	to, err := l.Formula(own, p, of)
	if err != nil {
		return "", fmt.Errorf("=%s %w", own, err)
	}
	to = formula.Unmarked(to) // given with a mark where it was led from a cell's
	if strings.Contains(to, "#REF!") && !strings.Contains(own, "#REF!") {
		return "", fmt.Errorf("=%s reads what is not there any more", own)
	}
	if f != given {
		now, _ := l.Place(p)
		if to != formula.FillRow(f, now.Row) {
			return "", fmt.Errorf("=%s: a row {r} that is fixed cannot be told apart from others now", given)
		}
		to = formula.FillRow(given, now.Row)
	}
	return to, nil
}

// named tells what is wrong with a formula that reads by a name, or a table's,
// which the workbook does not have now though it did.
//
// Or by one that stands for cells of some of the rows that were sorted: another
// row's now.
func (l leader) named(f, on string) error {
	if err := named(l.was, l.now, f); err != nil {
		return err
	}
	was, now := l.was.Defined(on), l.now.Defined(on)
	for _, n := range formula.DepsOf(f).Names {
		before, ok := was(n)
		after, there := now(n)
		if !ok || !there || !formula.HasRefs(before) {
			continue
		}
		to, err := l.Formula(before, xlsx.CellAt{Sheet: on}, grid.Range{})
		if err != nil {
			return fmt.Errorf("reads the name %s, which %w", n, err)
		}
		if to != after {
			return fmt.Errorf("reads the name %s, which stands for other cells then", n)
		}
	}
	return nil
}

// Named tells which of some commands reads by a name the workbook st does not
// have, though the one they were run on did.
func (was *HeldRun) Named(st *xlsx.State, steps []HeldStep) (int, error) {
	before, err := was.before.Grid()
	if err != nil {
		return 0, nil // a CSV file: no names
	}
	now, err := st.Grid()
	if err != nil {
		return 0, nil
	}
	for i, step := range steps {
		var fs []string
		for _, w := range step.Args {
			fs = append(fs, equalled.FindAllString(w, -1)...)
		}
		for _, f := range append(fs, equalled.FindAllString(string(step.Input), -1)...) {
			f = strings.TrimSpace(f[1:])
			if err := named(before, now, f); err != nil {
				return i, fmt.Errorf("=%s %w", f, err)
			}
		}
	}
	return 0, nil
}

var equalled = regexp.MustCompile(`=[^\t\n]+`)

func named(was, now *grid.Workbook, f string) error {
	d := formula.DepsOf(f)
	if len(d.Names)+len(d.Tables) == 0 {
		return nil
	}
	has := func(wb *grid.Workbook, name string) bool {
		return slices.ContainsFunc(wb.Names, func(n grid.DefinedName) bool { return strings.EqualFold(n.Name, name) })
	}
	for _, n := range d.Names {
		if has(was, n) && !has(now, n) {
			return fmt.Errorf("reads the name %s, which the workbook does not have then", n)
		}
	}
	table := func(wb *grid.Workbook, name string) *grid.NamedTable {
		for _, s := range wb.Sheets {
			for i, t := range s.Tables {
				if strings.EqualFold(t.Name, name) {
					return &s.Tables[i]
				}
			}
		}
		return nil
	}
	for _, n := range d.Tables {
		before, after := table(was, n), table(now, n)
		if before != nil && after == nil {
			return fmt.Errorf("reads the table %s, which the workbook does not have then", n)
		}
		if before == nil {
			continue
		}
		for _, col := range before.Columns {
			if strings.Contains(strings.ToLower(f), strings.ToLower(col)) && !slices.ContainsFunc(after.Columns, func(c string) bool { return strings.EqualFold(c, col) }) {
				return fmt.Errorf("reads the column %s of the table %s, which has none of that name then", col, n)
			}
		}
	}
	return nil
}

// blank tells whether cells held nothing before the command.
func (l leader) blank(sheet string, r grid.Range) bool {
	sh := l.was.Sheet(sheet)
	if sh == nil {
		return true
	}
	for row := r.R1; row <= min(r.R2, sh.Rows()); row++ {
		for c := r.C1; c <= min(r.C2, sh.RowLen(row)); c++ {
			if x := sh.At(row, c); x != nil && !x.IsEmpty() {
				return false
			}
		}
	}
	return true
}

// says tells whether cells of one row held anything typed.
func (l leader) says(sheet string, r grid.Range) bool {
	sh := l.was.Sheet(sheet)
	if sh == nil || r.R1 > sh.Rows() {
		return false
	}
	for c := r.C1; c <= min(r.C2, sh.RowLen(r.R1)); c++ {
		if x := sh.At(r.R1, c); x != nil && !x.IsEmpty() && x.Formula == "" {
			return true
		}
	}
	return false
}

// wentWithRow tells whether a cell is gone with its row, or its column, that held
// other things too.
func (l leader) wentWithRow(ref string) bool {
	if strings.Contains(ref, "[") {
		return false
	}
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known || r == nil || r.Rows() > 1 || r.Cols() > 1 {
		return false
	}
	if _, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: r.R1, Col: r.C1}); ok {
		return false
	}
	if _, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: r.R1}); !ok {
		return !l.blank(sheet, grid.Range{R1: r.R1, C1: 1, R2: r.R1, C2: grid.MaxCols})
	}
	return false
}

func lostRow(sheet string, row int) error {
	return fmt.Errorf("row %d of %s, which it filled, is not there any more", row, grid.QuoteSheet(sheet))
}

// dropped tells whether rows a command brought have no place now. A cell written in
// a row of others goes with that row; a row that held nothing else was the
// command's own, and dropping it would lose what it says.
func (l leader) dropped(ref string, n int, rows [][]string, lots []lot) error {
	sheet, _, known, err := l.parse(ref)
	if err != nil || !known {
		return err
	}
	first, err := l.first(ref)
	if err != nil {
		return err
	}
	for i := range n {
		row := first.R1 + i
		if slices.ContainsFunc(lots, func(x lot) bool { return x.from.R1 <= row && row <= x.from.R2 }) ||
			!slices.ContainsFunc(rows[i], func(s string) bool { return s != "" && s[0] != '=' }) {
			continue
		}
		if l.blank(sheet, grid.Range{R1: row, C1: 1, R2: row, C2: grid.MaxCols}) {
			return lostRow(sheet, row)
		}
	}
	return nil
}

// cellsNamed is text that names cells, as a formula does.
var cellsNamed = regexp.MustCompile(`(?i)(^|[^\p{L}\p{N}_])\$?[a-z]{1,3}\$?[0-9]+($|[^\p{L}\p{N}_(])`)

var letters = regexp.MustCompile(`^[A-Z]{1,3}$`)

func (l leader) word(k wordKind, w, sheet string, words []string) (string, error) {
	if k == isAddr || k == isTable { // what it is not about, but points to or reads
		ref := strings.TrimPrefix(w, "#")
		if k == isTable {
			_, ref, _ = strings.Cut(w, "=")
		}
		if l.narrow != nil {
			l.Lead = l.narrow
		}
		if on, r, known, err := l.parse(ref); err == nil && known && r != nil && l.Torn(on, *r) {
			return "", fmt.Errorf("%s: %w", w, errTorn)
		}
	}
	switch k {
	case isHeld:
		return "", fmt.Errorf("%s: where that is cannot be told", w)
	case isSheet:
		return l.sheet(w)
	case isBlock:
		if w == "off" || w == "" {
			return w, nil
		}
		if sheet != "" && !strings.ContainsAny(w, "![") && !l.isSheet(w) { // of the sheet the command names
			to, err := l.block(grid.QuoteSheet(sheet) + "!" + w)
			return to[strings.LastIndexByte(to, '!')+1:], err
		}
		return l.block(w)
	case isSpot:
		at, r, known, err := l.parse(l.on(w, sheet))
		if err != nil || !known || r == nil {
			return w, err
		}
		to, ok := l.Stays(xlsx.CellAt{Sheet: at, Row: r.R1, Col: r.C1})
		if !ok {
			return "", gone(w)
		}
		if sheet != "" && !strings.ContainsAny(w, "![") {
			return grid.CellName(to.Row, to.Col), nil
		}
		return grid.FormatRef(to.Sheet, grid.Range{R1: to.Row, C1: to.Col, R2: to.Row, C2: to.Col}), nil
	case isTable:
		name, ref, ok := strings.Cut(w, "=")
		if !ok {
			return w, nil
		}
		to, err := l.block(ref)
		return name + "=" + to, err
	case isColumn:
		if name, _, _ := strings.Cut(w, "="); letters.MatchString(strings.ToUpper(name)) {
			return "", fmt.Errorf("%s: whether that is a column's letter cannot be told", w)
		}
		return w, nil
	case isFreeze:
		if n, err := strconv.Atoi(w); err == nil && sheet != "" { // so many rows
			if l.Sorted(sheet) {
				n, err = l.frozen(sheet, n)
				return strconv.Itoa(n), err
			}
			if err := l.across(sheet, grid.Range{R1: 1, C1: 1, R2: n, C2: grid.MaxCols}); n > 0 && err != nil {
				return "", err
			}
			for row := n; row > 0; row-- {
				if to, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: row}); ok {
					return strconv.Itoa(to.Row), nil
				}
			}
			if n > 0 {
				return "", gone(fmt.Sprintf("rows 1 to %d of %s", n, grid.QuoteSheet(sheet)))
			}
		}
		row, col, ok := grid.ParseCell(w)
		if !ok {
			return w, nil
		}
		if on := cmp.Or(sheet, l.ownSheet()); l.Sorted(on) {
			n, err := l.frozen(on, row-1)
			if err != nil {
				return "", err
			}
			to, ok := l.Place(xlsx.CellAt{Sheet: on, Col: col})
			if !ok {
				return "", gone(w)
			}
			return grid.CellName(n+1, to.Col), nil
		} else if err := l.across(on, grid.Range{R1: 1, C1: 1, R2: row, C2: grid.MaxCols}); err != nil {
			return "", err
		}
		return l.word(isBlock, w, sheet, words)
	case isAddr:
		at, hash := strings.CutPrefix(w, "#")
		if !strings.Contains(at, "!") || strings.Contains(at, "://") || strings.HasPrefix(at, "mailto:") {
			return w, nil
		}
		to, err := l.block(at)
		if hash {
			to = "#" + to
		}
		return to, err
	case isDrawn:
		if _, err := l.key(w); err == nil {
			return l.word(isKey, w, sheet, words)
		}
		var out []string
		for _, one := range strings.Split(w, ",") {
			to, err := l.key(one)
			if err != nil {
				_, r, known, wrong := l.parse(l.on(one, sheet))
				switch {
				case strings.EqualFold(one, "none"):
					to, err = one, nil
				case wrong != nil || !known || r == nil:
					to, err = l.word(isHeld, one, sheet, words) // the name of a series, wherever that is read
				default:
					to, err = l.word(isBlock, one, sheet, words)
				}
			}
			if err != nil {
				return "", err
			}
			out = append(out, to)
		}
		return strings.Join(out, ","), nil
	case isKey:
		if to, err := l.key(w); err == nil {
			return to, nil
		}
		var out []string
		for _, one := range strings.Split(w, ",") { // --y takes several
			to, err := l.key(one)
			if err != nil {
				return "", err
			}
			out = append(out, to)
		}
		return strings.Join(out, ","), nil
	}
	return w, nil
}

// A Took is the column that a word of a command stood for when it ran (a key of a
// sort, --x and --y of a chart, a condition of a filter): said by the command itself, so that what leads it
// and what finds it cannot come to two answers.
type Took struct {
	At   xlsx.CellAt // the first cell of the column among those it was about
	word string      // as it was given
	pre  string      // what stands before the column in it: "price (" of "price (C) > 5"
	rest string      // what follows the column in it: ":desc"
	name bool        // it is the column's header, not its letter
	// Of a fill: the cells it starts from, and all of the series. At is the first.
	from, all grid.Range
}

// tookColumn notes the column a word stood for.
func (a *app) tookColumn(sheet string, row, col int, word, rest string, name bool) {
	if a.session != nil {
		a.session.took = append(a.session.took, Took{At: xlsx.CellAt{Sheet: sheet, Row: row, Col: col}, word: word, rest: rest, name: name})
	}
}

// key leads a word that stood for a column: its letter is that of where the column
// is now. A header stays as it is (whether it is still that column's is seen when
// the command has run: see HeldRun.Took).
func (l leader) key(w string) (string, error) {
	for _, t := range l.took {
		if t.word != w {
			continue
		}
		if t.name {
			return w, nil
		}
		to, ok := l.Place(t.At)
		if !ok {
			if to, ok = l.Place(xlsx.CellAt{Sheet: t.At.Sheet, Col: t.At.Col}); !ok {
				return "", gone("column " + strings.TrimSuffix(strings.TrimPrefix(w, t.pre), t.rest))
			}
		}
		return t.pre + grid.ColName(to.Col) + t.rest, nil
	}
	return "", fmt.Errorf("%s: which column that was is not known", w)
}

// Took are the columns the words of the commands stood for, each with the command
// it was given to.
func (r *HeldRun) Took() (took []Took, of []int) {
	step := 0
	for i, t := range r.session.took {
		for r.tookBy[step] <= i {
			step++
		}
		took, of = append(took, t), append(of, step)
	}
	return took, of
}

// tookIn are those of one command.
func (r *HeldRun) tookIn(step int) []Took {
	from := 0
	if step > 0 {
		from = r.tookBy[step-1]
	}
	return r.session.took[from:r.tookBy[step]]
}

// SameFirst tells whether the sheet that a command is about where it names none is
// called the same in another version as in the one the run began with.
func (r *HeldRun) SameFirst(st *xlsx.State) bool {
	a, errA := r.before.Grid()
	b, errB := st.Grid()
	if errA != nil || errB != nil {
		return true // no file yet, or a CSV file: one sheet
	}
	x, y := a.FirstVisible(), b.FirstVisible()
	return x != nil && y != nil && strings.EqualFold(x.Name, y.Name)
}

// SameSheet tells whether what a run's commands take where they name no sheet was
// the same as another time they were run: the first sheet, and for those that find
// sheets by themselves (script, do) all of them, in their order.
func (r *HeldRun) SameSheet(was *HeldRun) bool {
	if len(r.Starts) != len(was.Starts) {
		return false
	}
	for i := range r.Starts {
		a, errA := was.Starts[i].Grid()
		b, errB := r.Starts[i].Grid()
		if errA != nil || errB != nil {
			if (errA == nil) != (errB == nil) {
				return false
			}
			continue // no file yet, or a CSV file: one sheet
		}
		if x, y := a.FirstVisible(), b.FirstVisible(); x == nil || y == nil || !strings.EqualFold(x.Name, y.Name) {
			return false
		}
		if len(was.Steps[i].Args) > 0 && slices.Contains([]string{"do", "script"}, was.Steps[i].Args[0]) &&
			!slices.EqualFunc(a.Sheets, b.Sheets, func(x, y *grid.Sheet) bool { return strings.EqualFold(x.Name, y.Name) && x.Hidden == y.Hidden }) {
			return false
		}
	}
	return true
}

// written is where the cells stand that rows given to write go to.
func (l leader) written(ref string, rows [][]string) ([]lot, error) {
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known {
		return nil, err
	}
	at := grid.Range{R1: 1, C1: 1}
	if r != nil {
		at = *r
	}
	wide := 1
	for _, row := range rows {
		wide = max(wide, len(row))
	}
	at.R2, at.C2 = at.R1+len(rows)-1, at.C1+wide-1
	return l.lots(grid.QuoteSheet(sheet) + "!" + asRange(at))
}

// rows leads the formulas in rows given to write, and gives the rows too, but
// for JSON (nil).
func (l leader) rows(step HeldStep, ref string, below bool) ([]byte, [][]string, error) {
	sheet, r, err := analyze.Resolve(l.was, ref)
	if err != nil { // a sheet it makes: its formulas may read others
		if sheet, r, _, err = l.parse(ref); err != nil {
			return nil, nil, err
		}
	}
	home := xlsx.CellAt{Sheet: sheet, Row: 1, Col: 1}
	if r != nil {
		home.Row, home.Col = r.R1, r.C1
	}
	if below && l.isSheet(sheet) {
		home.Row, home.Col = l.was.Sheet(sheet).Used().R2+1, 1
	}
	lead := func(f string, i, j int, of grid.Range) (string, error) {
		if !strings.HasPrefix(f, "=") {
			return f, nil
		}
		at := xlsx.CellAt{Sheet: sheet, Row: home.Row + i, Col: home.Col + j}
		if _, ok := l.Place(at); !ok && !below && l.isSheet(sheet) {
			return f, nil // gone: it is not written
		}
		if of.R1 == 0 {
			of = grid.Range{R1: at.Row, C1: at.Col, R2: at.Row, C2: at.Col}
		}
		to, err := l.own(f[1:], of, at)
		if err == nil && !below {
			if err = l.Spread(to, at); err != nil {
				err = fmt.Errorf("=%s %w", f[1:], err)
			}
		}
		if err != nil || !below {
			return "=" + to, err
		}
		// Where the rows go is found by the command: only a formula that says the
		// same for whatever row it is can be left to it.
		if now, ok := l.Place(at); ok && to == formula.FillRow(f[1:], now.Row) {
			return f, nil
		}
		return "", errors.New("the rows it appends have formulas that would read otherwise now")
	}
	trimmed := bytes.TrimSpace(step.Input)
	if len(trimmed) > 0 && (trimmed[0] == '[' || trimmed[0] == '{') {
		in, err := l.jsonRows(step.Input, func(f string, i, j int) (string, error) { return lead(f, i, j, grid.Range{}) })
		return in, nil, err
	}
	all := func(rows [][]string) error {
		fills := writtenDown(rows, home)
		for i := range rows {
			for j := range rows[i] {
				var of grid.Range
				if from, ok := fills[[2]int{i, j}]; ok {
					of = from
				}
				var err error
				if rows[i][j], err = lead(rows[i][j], i, j, of); err != nil {
					return err
				}
			}
		}
		return nil
	}
	if first, _, _ := bytes.Cut(trimmed, []byte("\n")); !bytes.Contains(first, []byte("\t")) && bytes.Contains(first, []byte(",")) {
		cr := csv.NewReader(bytes.NewReader(step.Input))
		cr.FieldsPerRecord, cr.LazyQuotes = -1, true
		recs, err := cr.ReadAll()
		if err != nil {
			return nil, nil, err
		}
		if err := all(recs); err != nil {
			return nil, nil, err
		}
		var out bytes.Buffer
		w := csv.NewWriter(&out)
		if err := w.WriteAll(recs); err != nil {
			return nil, nil, err
		}
		return out.Bytes(), recs, nil
	}
	text := strings.Split(strings.ReplaceAll(string(step.Input), "\r\n", "\n"), "\n")
	rows := make([][]string, len(text))
	for i, line := range text {
		rows[i] = strings.Split(line, "\t")
	}
	if err := all(rows); err != nil {
		return nil, nil, err
	}
	for i, cells := range rows {
		text[i] = strings.Join(cells, "\t")
	}
	if last := len(rows) - 1; text[last] == "" {
		rows = rows[:last]
	}
	return []byte(strings.Join(text, "\n")), rows, nil
}

// writtenDown finds the formulas in rows given to write that are one, filled
// down: by {r}, or each written out. They are led as a range's are, which the
// cells below each other that have it are.
func writtenDown(rows [][]string, home xlsx.CellAt) map[[2]int]grid.Range {
	out := map[[2]int]grid.Range{}
	wide := 0
	for _, r := range rows {
		wide = max(wide, len(r))
	}
	own := func(i, j int) string {
		if i >= len(rows) || j >= len(rows[i]) || !strings.HasPrefix(rows[i][j], "=") {
			return ""
		}
		return formula.FillRow(rows[i][j][1:], home.Row+i)
	}
	for j := range wide {
		for i := 0; i < len(rows); i++ {
			f, last := own(i, j), i
			if f == "" {
				continue
			}
			for next := own(last+1, j); next != "" && next == formula.Shift(f, 1, 0); next = own(last+1, j) {
				f, last = next, last+1
			}
			for k := i; k <= last && last > i; k++ {
				out[[2]int{k, j}] = grid.Range{R1: home.Row + i, C1: home.Col + j, R2: home.Row + last, C2: home.Col + j}
			}
			i = last
		}
	}
	return out
}

func (l leader) jsonRows(data []byte, lead func(string, int, int) (string, error)) ([]byte, error) {
	rows, _, err := input.Table(bytes.NewReader(data), "json", false)
	if err != nil {
		return nil, err
	}
	for i, row := range rows {
		for j, v := range row {
			if v.Formula == "" {
				continue
			}
			to, err := lead("="+strings.TrimPrefix(v.Formula, "="), i, j)
			if err != nil {
				return nil, err
			}
			if to != "="+strings.TrimPrefix(v.Formula, "=") {
				return nil, errors.New("formulas in JSON rows are not led: give the rows as TSV or CSV")
			}
		}
	}
	if !json.Valid(data) {
		return nil, errors.New("the rows are not JSON")
	}
	return data, nil
}
