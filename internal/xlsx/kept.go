package xlsx

import (
	"math"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
)

// A value typed over a number format, as Excel has it (its answers are in
// testdata/typed_formats.txt):
//
//   - General takes the value's own format (sheets' house codes).
//   - A format someone chose stays, whatever is typed: every custom code,
//     and of the built-in ones the plain numbers' and text.
//   - A format Excel hands out itself, as it reads what is typed, gives way
//     to a value of another kind; a plain number never replaces one.

// handedOut are the built-in formats Excel hands out itself, by the kind of
// value each keeps (General: only plain numbers, of the kinds sheets reads).
var handedOut = map[int]grid.FormatKind{
	5: grid.Currency, 6: grid.Currency, 7: grid.Currency, 8: grid.Currency,
	9: grid.Percent, 10: grid.Percent,
	11: grid.General, 48: grid.General, // scientific
	12: grid.General, 13: grid.General, // fractions
	14: grid.Date, 15: grid.Date, 16: grid.Date, 17: grid.Date, 22: grid.Date,
	18: grid.Time, 19: grid.Time, 20: grid.Time, 21: grid.Time, 45: grid.Time, 46: grid.Time, 47: grid.Time,
	41: grid.General, 42: grid.General, 43: grid.General, 44: grid.General, // accounting
}

// handedCodes are their codes as Excel, openpyxl and excelize write them:
// one stored as a custom code is the built-in format all the same.
var handedCodes = map[string]int{
	`"$"#,##0_);("$"#,##0)`: 5, `"$"#,##0_);[Red]("$"#,##0)`: 6,
	`"$"#,##0.00_);("$"#,##0.00)`: 7, `"$"#,##0.00_);[Red]("$"#,##0.00)`: 8,
	"0%": 9, "0.00%": 10, "0.00E+00": 11, "# ?/?": 12, "# ??/??": 13,
	"mm-dd-yy": 14, "d-mmm-yy": 15, "d-mmm": 16, "mmm-yy": 17,
	"h:mm AM/PM": 18, "h:mm:ss AM/PM": 19, "h:mm": 20, "h:mm:ss": 21, "m/d/yy h:mm": 22,
	`_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`:                  41,
	`_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)`:         42,
	`_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)`:          43,
	`_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)`: 44,
	`_("$"* #,##0.00_)_("$"* (#,##0.00)_("$"* "-"??_)_(@_)`:    44, // openpyxl's
	"mm:ss": 45, "[h]:mm:ss": 46, "mmss.0": 47, "mm:ss.0": 47, "##0.0E+0": 48,
}

// plainParens drops the backslashes Excel writes before parentheses.
var plainParens = strings.NewReplacer(`\(`, "(", `\)`, ")")

// handed is the kind of value a number format handed out by Excel keeps;
// false for one someone chose.
func handed(id int, code string) (grid.FormatKind, bool) {
	if k, ok := handedOut[id]; ok {
		return k, true
	}
	if id, ok := handedCodes[plainParens.Replace(code)]; ok {
		return handedOut[id], true
	}
	if id >= 27 && id <= 36 || id >= 50 && id <= 81 {
		return grid.Date, true // a language's own dates: Excel was not asked
	}
	return grid.General, false
}

// keeps tells whether format cur stays as a value whose own format is typed
// is typed over it.
func (x *xfs) keeps(cur int, typed grid.Format) bool {
	if typed.Kind == grid.General {
		return true
	}
	id, code := x.numFmt(cur)
	if plainCode(code) == "General" {
		return false
	}
	if x.values {
		// A CSV file has no format to keep: a date over an amount is a date, a time over a date a time.
		if is := grid.ClassifyFormat(code).Kind; typed.Kind.IsTemporal() != is.IsTemporal() || (typed.Kind == grid.Time) != (is == grid.Time) {
			return false
		}
	}
	kind, ok := handed(id, code)
	if !ok {
		return !percentOverChosen(code, typed)
	}
	switch typed.Kind {
	case grid.Integer, grid.Decimal:
		return true
	case grid.Currency:
		return kind == grid.Currency && typed.Symbol == grid.ClassifyFormat(code).Symbol
	case grid.DateTime:
		return kind == grid.Date
	}
	return kind == typed.Kind
}

// percentOverChosen: a percent over a number or currency format someone
// chose becomes a percent here. Excel keeps the format when a script or Excel
// for the web enters 5%; whether it does when a person types it in desktop
// Excel is not known, and this waits for that answer. If it keeps it there
// too, this function goes.
func percentOverChosen(code string, typed grid.Format) bool {
	k := grid.ClassifyFormat(code).Kind
	return typed.Kind == grid.Percent && (k == grid.Integer || k == grid.Decimal || k == grid.Currency)
}

// undated is the style under which a plain number is written in a CSV file, which has no formats
// that could make a date of 1.5: none, where its cell's would. A result takes the cell's, as
// the date after one is a date.
func (x *xfs) undated(id int, v input.Value) int {
	if !x.values || v.Kind != grid.Number || v.Formula != "" || v.Result || v.Fmt.Kind != grid.General || !grid.ClassifyFormat(x.code(id)).Kind.IsTemporal() {
		return id
	}
	return 0
}

// typedUnder is typed for a cell over which recorded styling laid format cur
// after the value was typed. The percents held back (percentOverChosen) keep
// that, as they did.
func (x *xfs) typedUnder(cur int, typed grid.Format, with func(cur int, code string) (int, error)) (int, error) {
	if _, code := x.numFmt(cur); percentOverChosen(code, typed) {
		return cur, nil
	}
	return x.typed(cur, typed, with)
}

// ownValue is a value written that came with a format of its own, and the
// style its cell had once it was.
type ownValue struct {
	v     input.Value
	style int
	// stayed: the number format is the one the cell had.
	stayed bool
	// laid is the number format recorded styling left it at a save.
	laid string
}

// A Kept is a cell that does not show what was typed in it, for the number
// format it keeps.
type Kept struct {
	Sheet    string
	Row, Col int
	Code     string // the format kept
	// Typed is the value's own format; Num and Date1904, what the cell holds.
	Typed    grid.Format
	Num      float64
	Date1904 bool
	// Text is what the cell holds when its format, text (@), made what was
	// typed one: no number to calculate with.
	Text string
}

// Shows is what the cell shows.
func (k Kept) Shows() string {
	if k.Text != "" {
		return k.Text
	}
	return engine.FormatNumber(k.Num, k.Code, k.Date1904)
}

// AsTyped is the number format that shows a value whose own format is f as
// it was typed.
func AsTyped(f grid.Format) string {
	if f.Kind == grid.General {
		return "General"
	}
	if f.Kind == grid.DateTime && f.Decimals > 0 {
		return style.NumFmt(f, false) + ":ss"
	}
	return style.NumFmt(f, false)
}

// notShown tells whether a cell of format id shows something else than v,
// the value typed in it. A number rounded to its format's decimals is shown,
// as a plain one is; a percent rounded is not.
// stayed: the cell had this format before.
func (x *xfs) notShown(sheet string, row, col, id int, v input.Value, stayed, date1904 bool) (Kept, bool) {
	k := Kept{Sheet: sheet, Row: row, Col: col, Typed: v.Fmt, Num: v.Num, Date1904: date1904}
	if v.Kind != grid.Number || v.Formula != "" {
		return k, false
	}
	if v.Fmt.Kind == grid.General {
		h := x.hides(id)
		if h.how == hidesNothing {
			return k, false
		}
		k.Code = h.code
		return k, h.how.hides(v.Num, k.Shows())
	}
	if k.Code = x.code(id); k.Code == plainCode(style.NumFmt(v.Fmt, false)) {
		if v.Fmt.Kind != grid.DateTime || !stayed || grid.SerialToTime(v.Num, date1904).Second() == 0 {
			return k, false // its own
		}
	}
	day := 0
	if v.Fmt.Kind.IsTemporal() {
		t := grid.SerialToTime(v.Num, date1904)
		day = t.Day()
		p := engine.DatePartsOf(v.Num, k.Code)
		date := p.Year && p.Month && (p.Day || day == 1) // 2026-07-01 as Jul-26
		clock := (p.Hour || t.Hour() == 0) && (p.Minute || t.Minute() == 0) && (p.Second || t.Second() == 0)
		if t.Second() != 0 {
			k.Typed.Decimals = 1
		}
		switch v.Fmt.Kind {
		case grid.Date:
			return k, !date
		case grid.DateTime:
			return k, !date || !clock
		}
		if v.Fmt.Elapsed != grid.NotElapsed && grid.ClassifyFormat(k.Code).Elapsed == grid.NotElapsed {
			return k, true // 36:00 as 12:00
		}
		return k, !clock || !p.Hour && !p.Minute && !p.Second || p.Year || p.Month || p.Day
	}
	have := grid.ClassifyFormat(k.Code)
	switch {
	case have.Kind == grid.General && k.Code != "General":
		return k, true // no digits
	case v.Fmt.Kind == grid.Percent:
		_, frac, _ := strings.Cut(grid.ShowNumber(v.Num*100), ".")
		return k, have.Kind != grid.Percent || have.Decimals < len(frac)
	case v.Fmt.Kind == grid.Currency:
		return k, have.Kind != grid.Currency || have.Symbol != v.Fmt.Symbol
	}
	return k, have.Kind == grid.Percent || have.Kind.IsTemporal()
}

// A hiding is what a number format does to a plain number typed under it.
type hiding uint8

const (
	hidesNothing hiding = iota
	hidesPercent        // 5 as 500%
	hidesDate           // 5 as 1900-01-05
	hidesTime           // 5 as 00:00
	hidesHours          // 5 as 120:00
	hidesScaled         // 5000 as 5
	hidesDigits         // nothing, or a word
)

// hides tells whether what a cell of such a format shows is another number to
// a reader than the one typed, n. A share up to one is what a percent format
// is for, a part of a day a time's, and a day's serial a date's. Under hours
// counted on (1.5 as 36:00), a whole number is hours typed as days.
func (h hiding) hides(n float64, shows string) bool {
	switch h {
	case hidesPercent:
		return n > 1 || n < -1
	case hidesDate:
		return n < 29221 || n >= 73051 // else the serial of a day from 1980 to 2099, as a program writes one
	case hidesScaled:
		return n != 0
	case hidesTime:
		return n < 0 || n >= 1
	case hidesHours:
		return n != 0 && n == math.Trunc(n)
	case hidesDigits:
		return n != 0 && !strings.ContainsAny(shows, "0123456789")
	}
	return false
}

type hidingCode struct {
	how  hiding
	code string
}

// scaledCode is a number format that leaves out thousands: 0, or 0.0,,"M".
var scaledCode = regexp.MustCompile(`[0#?],+(?:[^0#?,.]|$)`)

// hides is what format id does to a plain number.
func (x *xfs) hides(id int) hidingCode {
	if h, ok := x.hiding[id]; ok {
		return h
	}
	h := hidingCode{code: x.code(id)}
	switch f := grid.ClassifyFormat(h.code); {
	case h.code == "General":
	case f.Kind == grid.Percent:
		h.how = hidesPercent
	case f.Kind == grid.Date, f.Kind == grid.DateTime:
		h.how = hidesDate
	case f.Kind == grid.Time:
		if h.how = hidesTime; strings.Contains(h.code, "[") {
			h.how = hidesHours // counted on: 36:00
		}
	case f.Kind == grid.General:
		h.how = hidesDigits
	case scaledCode.MatchString(h.code):
		h.how = hidesScaled
	}
	if x.hiding == nil {
		x.hiding = map[int]hidingCode{}
	}
	x.hiding[id] = h
	return h
}

// textUnder is a value typed with a format of its own as a cell formatted as
// text (@) takes it: as typed, as text. ok is false for any other.
func (x *xfs) textUnder(id int, v input.Value, date1904 bool) (input.Value, bool) {
	if v.Kind != grid.Number || v.Fmt.Kind == grid.General || v.Formula != "" || x.code(id) != "@" {
		return v, false
	}
	k := Kept{Typed: v.Fmt, Num: v.Num, Date1904: date1904}
	if v.Fmt.Kind.IsTemporal() && grid.SerialToTime(v.Num, date1904).Second() != 0 {
		k.Typed.Decimals = 1
	}
	return input.Value{Kind: grid.Text, Text: strings.TrimSpace(engine.FormatNumber(k.Num, AsTyped(k.Typed), date1904))}, true
}

// noteOwn notes a value written, for the report, where it came with a
// format of its own or its cell's makes another number of it. was is the
// format the cell had.
func (e *Editor) noteOwn(k cellKey, v input.Value, was, id int) {
	if v.Kind != grid.Number || v.Formula != "" {
		return // touch dropped what was noted before
	}
	x := e.xfsNow()
	if v.Fmt.Kind == grid.General && x.hides(id).how == hidesNothing {
		return
	}
	if e.ownFmt == nil {
		e.ownFmt = map[cellKey]ownValue{}
	}
	e.ownFmt[k] = ownValue{v: v, style: id, stayed: x.code(was) == x.code(id)}
}

// heldAlready tells whether a cell held the plain number written to it: a
// script that writes back what it read changes nothing.
func heldAlready(was grid.Cell, v input.Value) bool {
	return v.Fmt.Kind == grid.General && was.Kind == grid.Number && was.Formula == "" && was.Num == v.Num
}

// noteText notes a number or date typed into a cell formatted as text, which
// holds it as text.
func (e *Editor) noteText(sheet string, row, col int, typed, held input.Value) {
	if e.asText == nil {
		e.asText = map[cellKey]Kept{}
	}
	e.asText[keyOf(sheet, row, col)] = Kept{Sheet: sheet, Row: row, Col: col, Code: "@", Typed: typed.Fmt, Num: typed.Num, Date1904: e.wb.Date1904, Text: held.Text}
}

// stillOwn are the cells whose number format is as the value typed left it,
// not one given them since.
func (e *Editor) stillOwn() []cellKey {
	var out []cellKey
	if len(e.typed) > 0 && len(e.Records()) > 0 {
		// Recorded styling may yet lay a format over a plain number.
		for k, tc := range e.typed {
			if _, ok := e.ownFmt[k]; !ok && tc.v.Kind == grid.Number && tc.v.Formula == "" && tc.v.Fmt.Kind == grid.General {
				if e.ownFmt == nil {
					e.ownFmt = map[cellKey]ownValue{}
				}
				e.ownFmt[k] = ownValue{v: tc.v, style: tc.style}
			}
		}
	}
	for k, o := range e.ownFmt {
		if tc := e.typed[k]; tc != nil { // a table may have taken it in, with its look
			o.style = tc.style
		}
		if id, err := e.styleAt(k.sheet, k.row, k.col); err == nil {
			if c := e.xfsNow().code(id); c == e.xfsNow().code(o.style) || c == o.laid {
				out = append(out, k)
			}
		}
	}
	return out
}

// settleOwn types those values over the number format that recorded styling
// laid over their cells, as over any other, and lists the cells that do not
// show what was typed.
func (e *Editor) settleOwn(own []cellKey) error {
	e.kept = nil
	x := e.xfsNow()
	names := map[string]string{}
	for _, name := range e.f.GetSheetList() {
		names[strings.ToLower(name)] = name
	}
	for _, k := range own {
		o, sheet := e.ownFmt[k], names[k.sheet]
		id, err := e.styleAt(sheet, k.row, k.col)
		if err != nil {
			return err
		}
		was := o.style
		if tc := e.typed[k]; tc != nil {
			was = tc.style
		}
		if x.code(id) != x.code(was) {
			cur := id
			o.stayed = true
			if id, err = x.typedUnder(cur, o.v.Fmt, e.withNumFmt); err != nil {
				return err
			}
			if id != cur {
				cell := grid.CellName(k.row, k.col)
				if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
					return err
				}
			}
		}
		o.laid = x.code(id)
		e.ownFmt[k] = o
		if a, ok := x.notShown(sheet, k.row, k.col, id, o.v, o.stayed, e.wb.Date1904); ok {
			e.kept = append(e.kept, a)
		}
	}
	for k, a := range e.asText {
		if id, err := e.styleAt(names[k.sheet], k.row, k.col); err == nil && x.code(id) == "@" {
			e.kept = append(e.kept, a)
		}
	}
	return nil
}

// RecheckKept keeps what is still so of cells noted in the steps of a batch,
// in the file it left: a later step may have formatted them.
func RecheckKept(data []byte, kept []Kept) ([]Kept, error) {
	if len(kept) == 0 {
		return nil, nil
	}
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	sb, err := p.styleBook()
	if err != nil {
		return nil, err
	}
	defer sb.close()
	wants := map[string]map[int]bool{}
	for _, k := range kept {
		if wants[k.Sheet] == nil {
			wants[k.Sheet] = map[int]bool{}
		}
		wants[k.Sheet][k.Row] = true
	}
	read := map[string]*partLooks{}
	for sheet, want := range wants {
		if read[sheet], err = p.looks(parts[sheet], want); err != nil {
			return nil, err
		}
	}
	var out []Kept
	for _, k := range kept {
		if sb.x.code(read[k.Sheet].at(k.Row, k.Col)) == k.Code {
			out = append(out, k)
		}
	}
	return out, nil
}
