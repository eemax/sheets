package xlsx

import (
	"fmt"
	"reflect"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// What the cell value and formula don't say. Keep the shared string's
// index, or the inline string itself, not GetCellRichText's description
// of the fonts: that round trip loses run properties and phonetic guides.
// The strings and metadata are workbook-wide and immutable. Capture the
// pointers, never a view into a cell: a sort can overwrite it before use.
type cellPayload struct {
	shared      string
	storedError string // e.g. #VALUE! as a stand-in for a picture
	inline      reflect.Value
	runs        bool // r or rPh: tied to the text, unlike the phonetic display settings
	ph          *bool
	cm, vm      *uint
	ca, aca, bx bool // flags of the formula, not its result
}

func (p *cellPayload) hasText() bool { return p.shared != "" || p.inline.IsValid() }

func (e *Editor) payloadAt(sheet string, row, col int) (*cellPayload, error) {
	lay := e.layouts[sheet]
	if lay == nil || !lay.extra && !lay.valueMeta {
		return nil, nil
	}
	c := e.excelCell(sheet, row, col)
	if !c.IsValid() {
		if s := e.wb.Sheet(sheet); s != nil {
			if v := s.At(row, col); v != nil && !v.IsEmpty() {
				return nil, fmt.Errorf("cannot read the rich text or metadata of %s!%s; edit it in Excel", grid.QuoteSheet(sheet), grid.CellName(row, col))
			}
		}
		return nil, nil
	}
	p := cellPayload{
		ph: c.FieldByName("Ph").Interface().(*bool),
		cm: c.FieldByName("Cm").Interface().(*uint),
		vm: c.FieldByName("Vm").Interface().(*uint),
	}
	if field := c.FieldByName("F"); !field.IsNil() {
		// An array's cm follows its formula, the result's vm is
		// worked out again (see richerrors.go). Keep the other flags.
		if p.vm != nil && *p.vm != 0 {
			v := e.wb.Sheet(sheet).Get(row, col)
			if v.Kind == grid.Picture {
				return nil, fmt.Errorf("%s!%s has a formula returning a picture that sheets cannot reproduce; edit it in Excel", grid.QuoteSheet(sheet), grid.CellName(row, col))
			}
			if v.Kind != grid.Error || errorTypes[v.Text] == 0 {
				return nil, fmt.Errorf("%s!%s has a formula with value metadata that sheets cannot reproduce; edit it in Excel", grid.QuoteSheet(sheet), grid.CellName(row, col))
			}
		}
		p.cm, p.vm = nil, nil
		form := field.Elem()
		p.ca, p.aca, p.bx = form.FieldByName("Ca").Bool(), form.FieldByName("Aca").Bool(), form.FieldByName("Bx").Bool()
	} else {
		switch c.FieldByName("T").String() {
		case "e":
			if p.vm != nil {
				p.storedError = c.FieldByName("V").String()
			}
		case "s":
			if !lay.extra {
				break
			}
			f := e.f.whole("the cell's shared string")
			ref := c.FieldByName("V").String()
			if f.SharedStrings == nil {
				if _, err := e.f.GetCellValue(sheet, grid.CellName(row, col), excelize.Options{RawCellValue: true}); err != nil {
					return nil, err
				}
			}
			i, err := strconv.Atoi(strings.TrimSpace(ref))
			if err != nil || i < 0 || f.SharedStrings == nil || i >= len(f.SharedStrings.SI) {
				return nil, fmt.Errorf("cannot keep the shared text in %s!%s; enter it again in Excel", grid.QuoteSheet(sheet), grid.CellName(row, col))
			}
			si := &f.SharedStrings.SI[i]
			p.runs = len(si.R) > 0 || len(si.RPh) > 0
			if p.runs || si.PhoneticPr != nil {
				p.shared = ref
			}
		case "inlineStr":
			is := c.FieldByName("IS")
			if !is.IsNil() {
				si := is.Elem()
				p.runs = si.FieldByName("R").Len() > 0 || si.FieldByName("RPh").Len() > 0
				if p.runs || !si.FieldByName("PhoneticPr").IsNil() {
					p.inline = reflect.ValueOf(is.Interface())
				}
			}
		}
	}
	if p == (cellPayload{}) {
		return nil, nil
	}
	return &p, nil
}

func (p *cellPayload) place(e *Editor, sheet string, row, col int) error {
	c := e.excelCell(sheet, row, col)
	if !c.IsValid() {
		return fmt.Errorf("cannot keep the cell's rich text or metadata at %s!%s; edit it in Excel", grid.QuoteSheet(sheet), grid.CellName(row, col))
	}
	if p.storedError != "" {
		c.FieldByName("T").SetString("e")
		c.FieldByName("V").SetString(p.storedError)
	} else if p.shared != "" {
		c.FieldByName("T").SetString("s")
		c.FieldByName("V").SetString(p.shared)
	} else if p.inline.IsValid() {
		c.FieldByName("T").SetString("inlineStr")
		c.FieldByName("IS").Set(p.inline)
	}
	c.FieldByName("Ph").Set(reflect.ValueOf(p.ph))
	if field := c.FieldByName("F"); !field.IsNil() {
		form := field.Elem()
		form.FieldByName("Ca").SetBool(p.ca)
		form.FieldByName("Aca").SetBool(p.aca)
		form.FieldByName("Bx").SetBool(p.bx)
		return nil
	}
	c.FieldByName("Cm").Set(reflect.ValueOf(p.cm))
	c.FieldByName("Vm").Set(reflect.ValueOf(p.vm))
	if p.cm != nil {
		delete(e.patches.plain[sheet], grid.CellName(row, col))
	}
	return nil
}

// The old runs (and any phonetic offsets or rich value) cannot be
// attached to different text. Don't silently replace them by plain text.
func (e *Editor) checkRewrite(sheet string, row, col int, verb string) error {
	p, err := e.payloadAt(sheet, row, col)
	if err != nil || p == nil || !p.runs && p.cm == nil && p.vm == nil {
		return err
	}
	what := "cell metadata"
	if s := e.wb.Sheet(sheet); s != nil && s.Get(row, col).Kind == grid.Picture {
		what = "the picture in the cell"
	} else if p.runs {
		what = "rich text or phonetic guides"
	}
	return fmt.Errorf("cannot %s %s!%s without losing %s; edit it in Excel, or use set to give the cell a plain value first", verb, grid.QuoteSheet(sheet), grid.CellName(row, col), what)
}

func (l *layout) checkExtension(sheet string) error {
	if l != nil && l.extension != "" {
		return fmt.Errorf("%s!%s that sheets cannot keep; make this edit in Excel", grid.QuoteSheet(sheet), l.extension)
	}
	return nil
}

// Excelize rewrites the sheet, even cells outside the edited range.
func checkCellExtensions(wb *grid.Workbook, lays map[string]*layout) error {
	for _, s := range wb.Sheets {
		if err := lays[s.Name].checkExtension(s.Name); err != nil {
			return err
		}
	}
	return nil
}
