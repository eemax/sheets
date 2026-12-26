package xlsx

import (
	"bytes"
	"cmp"
	"encoding/xml"
	"fmt"
	"io"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// takes refuses a rule's formulas, as a file holds them, that nobody could enter into this
// workbook: over one of Excel's limits, or naming a sheet there is none of. It is asked of
// what is typed, never of a rule that is in the workbook already.
func (e *Editor) takes(stored ...string) error {
	for _, f := range stored {
		if err := takesFormula(f, func(name string) error { _, err := e.sheetName(name); return err }); err != nil {
			return err
		}
	}
	return nil
}

func takesFormula(stored string, sheet func(name string) error) error {
	f := formula.FromFile(stored)
	if err := formula.Enterable(formula.Unmarked(f)); err != nil {
		return formula.Explain(formula.Unmarked(f), err)
	}
	for _, name := range formula.SheetsNamed(f) {
		if err := sheet(name); err != nil {
			return fmt.Errorf("=%s: %w", brief(formula.ShowAt(f)), err)
		}
	}
	return nil
}

// ruleCfvo is where a scale, a bar or a set of icons changes.
type ruleCfvo struct {
	Type string `xml:"type,attr"`
	Val  string `xml:"val,attr"`
	F    string `xml:"f"`
}

type ruleMarks struct {
	Formulas     []string   `xml:"formula"`
	Formulas2010 []string   `xml:"f"`
	Scale        []ruleCfvo `xml:"colorScale>cfvo"`
	Bar          []ruleCfvo `xml:"dataBar>cfvo"`
	Icons        []ruleCfvo `xml:"iconSet>cfvo"`
}

// ruleParts is what of a sheet's part holds formulas and is no cell.
type ruleParts struct {
	Conds []struct {
		Sqref string      `xml:"sqref,attr"`
		Rules []ruleMarks `xml:"cfRule"`
	} `xml:"conditionalFormatting"`
	Conds2010 []struct {
		Sqref string      `xml:"sqref"`
		Rules []ruleMarks `xml:"cfRule"`
	} `xml:"extLst>ext>conditionalFormattings>conditionalFormatting"`
	Valids     []sightValidation `xml:"dataValidations>dataValidation"`
	Valids2010 []sightValidation `xml:"extLst>ext>dataValidations>dataValidation"`
}

// RuleFormulas are the formulas of a workbook's conditional formats and validations, as
// sheets holds them.
func (u *Unpacked) RuleFormulas() ([]grid.RuleFormula, error) {
	p, parts, err := openPkg(u.data)
	if err != nil {
		return nil, err
	}
	p.shared = u
	var out []grid.RuleFormula
	for sheet, part := range parts {
		b, err := p.readSized(part)
		if err != nil {
			continue // a sheet that cannot be read is said to be elsewhere
		}
		var x ruleParts
		i, j := besideRows(b)
		if !bytes.Contains(b[j:], []byte("cfRule")) && !bytes.Contains(b[j:], []byte("dataValidation")) {
			continue
		}
		if xml.NewDecoder(io.MultiReader(bytes.NewReader(b[:i]), bytes.NewReader(b[j:]))).Decode(&x) != nil {
			continue
		}
		add := func(kind, where string, fs ...string) {
			for _, f := range fs {
				if f = strings.TrimSpace(f); f != "" {
					out = append(out, grid.RuleFormula{Sheet: sheet, Where: strings.TrimSpace(where), Kind: kind, Formula: formula.FromFile(f)})
				}
			}
		}
		cond := func(where string, rules []ruleMarks) {
			for _, r := range rules {
				add("conditional format", where, slices.Concat(r.Formulas, r.Formulas2010)...)
				for _, m := range slices.Concat(r.Scale, r.Bar, r.Icons) {
					if m.Type == "formula" {
						add("conditional format", where, cmp.Or(m.F, m.Val))
					}
				}
			}
		}
		for _, c := range x.Conds {
			cond(c.Sqref, c.Rules)
		}
		for _, c := range x.Conds2010 {
			cond(c.Sqref, c.Rules)
		}
		for _, v := range slices.Concat(x.Valids, x.Valids2010) {
			if v.Type != "" && v.Type != "none" {
				add("validation", cmp.Or(v.Sqref, v.Sqref2010), cmp.Or(v.Formula1.F, v.Formula1.Text), cmp.Or(v.Formula2.F, v.Formula2.Text))
			}
		}
	}
	slices.SortStableFunc(out, func(a, b grid.RuleFormula) int { return cmp.Compare(a.Sheet, b.Sheet) })
	return out, nil
}

// besideRows is where the element of a sheet's rows begins and ends, whatever its prefix:
// the end of the part for none.
func besideRows(b []byte) (from, to int) {
	from, to = len(b), len(b)
	name := []byte("sheetData")
	i := bytes.Index(b, name)
	if i < 0 {
		return 0, 0
	}
	from = bytes.LastIndexByte(b[:i], '<')
	end := bytes.IndexByte(b[i:], '>')
	if from < 0 || end < 0 {
		return 0, 0
	}
	if to = i + end + 1; b[to-2] == '/' {
		return from, to
	}
	last := bytes.LastIndex(b, name)
	if end = bytes.IndexByte(b[last:], '>'); last == i || end < 0 {
		return 0, 0
	}
	return from, last + end + 1
}
