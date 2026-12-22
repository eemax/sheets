package xlsx

import (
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
}

// Shows is what the cell shows.
func (k Kept) Shows() string { return engine.FormatNumber(k.Num, k.Code, k.Date1904) }

// AsTyped is the number format that shows a value whose own format is f as
// it was typed.
func AsTyped(f grid.Format) string {
	if f.Kind == grid.DateTime && f.Decimals > 0 {
		return style.NumFmt(f, false) + ":ss"
	}
	return style.NumFmt(f, false)
}

// notShown tells whether a cell of format id shows something else than v,
// the value typed in it. A number rounded to its format's decimals is shown,
// as a plain one is; a percent rounded is not.
func (x *xfs) notShown(sheet string, row, col, id int, v input.Value, date1904 bool) (Kept, bool) {
	k := Kept{Sheet: sheet, Row: row, Col: col, Typed: v.Fmt, Num: v.Num, Date1904: date1904}
	if v.Kind != grid.Number || v.Fmt.Kind == grid.General {
		return k, false
	}
	if k.Code = x.code(id); k.Code == plainCode(style.NumFmt(v.Fmt, false)) {
		return k, false // its own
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
// format of its own.
func (e *Editor) noteOwn(k cellKey, v input.Value, id int) {
	if v.Kind != grid.Number || v.Fmt.Kind == grid.General {
		return // touch dropped what was noted before
	}
	if e.ownFmt == nil {
		e.ownFmt = map[cellKey]ownValue{}
	}
	e.ownFmt[k] = ownValue{v: v, style: id}
}

// stillOwn are the cells whose number format is as the value typed left it,
// not one given them since.
func (e *Editor) stillOwn() []cellKey {
	var out []cellKey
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
		if a, ok := x.notShown(sheet, k.row, k.col, id, o.v, e.wb.Date1904); ok {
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
