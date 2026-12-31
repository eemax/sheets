package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"maps"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// This file is the editor's side of targeted styling: sheets style, cond,
// validate and view. What fmt would strip is recorded (see records.go).

// used is the used range of a sheet as edited so far.
func (e *Editor) used(sheet string) grid.Range {
	if ext, ok := e.extent[sheet]; ok {
		return ext
	}
	// A formula may spell the sheet otherwise (data!A1 for Data).
	for name, ext := range e.extent {
		if strings.EqualFold(name, sheet) {
			return ext
		}
	}
	if s := e.wb.Sheet(sheet); s != nil {
		if u := e.extentOf(s); !u.Empty() {
			return u
		}
	}
	return grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
}

// extentOf is what of a sheet as read is in use.
func (e *Editor) extentOf(s *grid.Sheet) grid.Range {
	if e.thin != nil && e.sameCells() {
		return e.thin.from.usedOf(s)
	}
	return s.Used()
}

func (e *Editor) styler() *styler {
	if e.st == nil {
		e.st = newStyler(e.f)
	}
	return e.st
}

// StyleResult is what sheets style did.
type StyleResult struct {
	Range    string   `json:"range"`    // the cells it styled
	Recorded bool     `json:"recorded"` // fmt keeps it
	Notes    []string `json:"notes,omitempty"`
	// Ruled says that conditional formats are on some of the cells, which may
	// paint over the look (see PaintedOver).
	Ruled bool `json:"-"`
}

// Style lays a look over a range (whole rows: their used part)
// and records it, so that fmt keeps it.
func (e *Editor) Style(sheet string, r grid.Range, l *Look) (StyleResult, error) {
	return e.style(sheet, r, l, addRecord)
}
func (e *Editor) style(sheet string, r grid.Range, l *Look, recordStyle func(*excelize.File, Record) (bool, error)) (StyleResult, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return StyleResult{}, err
	}
	rows := clip(r, e.used(sheet))
	at := rows
	if r.OpenDown() && (l.CellStyle() || l.Width != 0) {
		at = r
	}
	if err := e.checkPivot(sheet, at); err != nil {
		return StyleResult{}, err
	}
	if l.Merge != nil && *l.Merge && rows.Rows() == 1 && rows.Cols() == 1 {
		return StyleResult{}, fmt.Errorf("%s is one cell: merge joins the cells of a range", grid.FormatRef(sheet, rows))
	}
	e.give(sheet, at)
	st := e.styler()
	before := len(st.Notes())
	err = st.apply(sheet, at, l, &rows)
	e.dropMerges()
	if err != nil {
		return StyleResult{}, err
	}
	// General chosen after typing a formula is an override too.
	if len(e.dates) > 0 && strings.EqualFold(l.NumFmt, "General") {
		name := strings.ToLower(sheet)
		if at.Rows()*at.Cols() < len(e.dates) {
			for r := at.R1; r <= at.R2; r++ {
				for c := at.C1; c <= at.C2; c++ {
					delete(e.dates, cellKey{name, r, c})
				}
			}
		} else {
			for k := range e.dates {
				if k.sheet == name && at.Contains(k.row, k.col) {
					delete(e.dates, k)
				}
			}
		}
	}
	if l.Merge != nil {
		e.mergesChanged(sheet, rows)
	}
	if l.Height > 0 {
		e.rowsShown(sheet) // a row of no height was a hidden one
	}
	res := StyleResult{Range: grid.FormatRef(sheet, at), Notes: st.Notes()[before:], Ruled: e.run == nil && e.ruled(sheet, r)}
	// Merges stay through fmt on their own.
	var kept []string
	for _, w := range l.Words() {
		if lw := strings.ToLower(w); lw != "merge" && lw != "unmerge" {
			kept = append(kept, w)
		}
	}
	if len(kept) == 0 {
		return res, nil
	}
	res.Recorded, err = recordStyle(e.f.beside(), Record{Kind: "style", Sheet: sheet, Areas: []grid.Range{r}, Args: kept})
	if err == nil && !res.Recorded {
		res.Notes = append(res.Notes, "too long to record: fmt will not keep it")
	}
	return res, err
}

// ruled tells whether conditional formats are on some of the cells of r.
func (e *Editor) ruled(sheet string, r grid.Range) bool {
	sec := e.patches.conds[sheet]
	return sec != nil && slices.ContainsFunc(slices.Concat(sec.blocks, sec.ext), func(el []byte) bool {
		return overlaps(sqrefRanges(condSqref(el)), []grid.Range{r})
	})
}

// Records lists the record, in order.
func (e *Editor) Records() []Record {
	recs, _ := readRecords(e.f.beside())
	return recs
}

// Unrecord removes entries of the record by number; the styling stays
// until fmt runs.
func (e *Editor) Unrecord(seqs []int) error {
	recs, _ := readRecords(e.f.beside())
	for _, seq := range seqs {
		found := false
		for _, r := range recs {
			if r.Seq == seq {
				found = true
				if err := dropRecords(e.f.beside(), r.name); err != nil {
					return err
				}
			}
		}
		if !found {
			return fmt.Errorf("no recorded styling numbered %d (sheets style --list shows them)", seq)
		}
	}
	return nil
}

// Cond adds a conditional format to a range, and records it so that fmt
// keeps it.
func (e *Editor) Cond(sheet string, r grid.Range, ws []string) (string, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return "", err
	}
	at := clip(r, e.used(sheet))
	return grid.FormatRef(sheet, at), e.condOn(sheet, []grid.Range{at}, ws)
}

// condOn is Cond over one range or several, its formulas written for their top
// row and left column.
func (e *Editor) condOn(sheet string, cells []grid.Range, ws []string) error {
	for _, r := range cells {
		if err := e.checkPivot(sheet, r); err != nil {
			return err
		}
	}
	first := topLeft(cells)
	ru, err := parseRule(ws, grid.Range{R1: first[0], C1: first[1], R2: first[0], C2: first[1]})
	if err != nil {
		return err
	}
	if ru.address != "" {
		e.warnings = append(e.warnings, fmt.Sprintf("the rule compares with the text %q. To read that cell use =%s", ru.address, ru.address))
	}
	text := Record{Kind: "cond", Args: ws}.Text()
	var existing []Record
	if e.run != nil {
		at := box(cells)
		existing = e.run.cells[keyOf(sheet, at.R1, at.C1)]
	} else {
		existing = e.condRecords(sheet)
	}
	for _, rec := range existing {
		if sameCells(rec.Areas, cells) && rec.Text() == text {
			return nil // there already
		}
	}
	typed := []string{ru.opts.Value, ru.opts.MinValue, ru.opts.MaxValue}
	if ru.opts.Type == "formula" {
		typed = append(typed, ru.opts.Criteria)
	}
	if err := e.takes(typed...); err != nil {
		return err
	}
	if err := e.addRule(sheet, cells, ru); err != nil {
		return err
	}
	e.give(sheet, cells...)
	record := Record{Kind: "cond", Sheet: sheet, Areas: cells, Args: ws}
	if e.run == nil {
		return e.addRecord(record)
	}
	kept, err := e.run.addRunRecord(e.f.beside(), record)
	if err == nil && !kept {
		e.lostRecord(record)
	}
	return err
}

// CondFormats lists the conditional formats of a sheet.
func (e *Editor) CondFormats(sheet string) ([]CondFormat, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return nil, err
	}
	sec := e.patches.conds[sheet]
	if sec == nil {
		return nil, nil
	}
	return condFormats(sec.xml(), sheet, e.Records())
}

// within tells whether every range lies inside r.
func within(rs []grid.Range, r grid.Range) bool {
	for _, x := range rs {
		if !r.Contains(x.R1, x.C1) || !r.Contains(x.R2, x.C2) {
			return false
		}
	}
	return len(rs) > 0
}

// Validate adds a data validation rule to a range, replacing the rules
// that lie within it.
func (e *Editor) Validate(sheet string, r grid.Range, rule ValidationRule) (string, error) {
	return e.validate(sheet, r, rule, true)
}

func (e *Editor) validate(sheet string, r grid.Range, rule ValidationRule, clear bool) (string, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return "", err
	}
	at := clip(r, e.used(sheet))
	if err := e.checkPivot(sheet, at); err != nil {
		return "", err
	}
	dv, err := rule.dataValidation(at)
	if err != nil {
		return "", err
	}
	if err := e.takes(unescapeXML(dv.Formula1), unescapeXML(dv.Formula2)); err != nil {
		return "", err
	}
	for _, f := range []*string{&dv.Formula1, &dv.Formula2} { // without the sheet's own name, as Excel writes it
		was := unescapeXML(*f)
		if own := formula.OwnSheet(was, sheet); own != was {
			*f = escapeXML(own)
		}
	}
	// Rules must not overlap: the target leaves the ranges of others.
	if clear {
		if _, err := e.ClearValidation(sheet, &at); err != nil {
			return "", err
		}
	}
	e.give(sheet, at)
	return grid.FormatRef(sheet, at), e.f.beside().AddDataValidation(sheet, dv)
}

// Validations lists the data validation rules of a sheet.
func (e *Editor) Validations(sheet string) ([]Validation, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return nil, err
	}
	if len(e.patches.dvOrder[sheet]) > 0 {
		// A cut already brought the extension's rules into the main list.
		dvs, err := e.validationsNow(sheet)
		return describeValidations(dvs), err
	}
	return validations(e.f.beside(), sheet)
}

// ClearValidation takes the cells of r out of every rule's range, as
// Excel's Clear All does for a selection (all of the sheet's rules when r
// is nil). It returns how many rules it changed or removed.
func (e *Editor) ClearValidation(sheet string, r *grid.Range) (int, error) {
	if err := e.checkPivotRules(sheet, r); err != nil {
		return 0, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return 0, err
	}
	if err := e.plainValidations(sheet); err != nil {
		return 0, err
	}
	dvs, err := e.validationsNow(sheet)
	if err != nil {
		return 0, err
	}
	n := 0
	for _, dv := range dvs {
		on := partsOver(sqrefRanges(dv.Sqref), r)
		if len(on) > 0 {
			n++
		}
		e.give(sheet, on...)
	}
	if n == 0 {
		return 0, nil
	}
	if r == nil {
		return n, e.f.beside().DeleteDataValidation(sheet)
	}
	return n, e.cutValidations(sheet, dvs, *r)
}

// cutValidations takes the cells of r out of the rules dvs of a sheet.
// excelize puts the columns of every rule on the sheet in map order as it
// does, another on each run, and a rule's formulas read from the first cell
// of its first range: so the order each rule had is noted, for reading them
// (see validationsNow) and saving them (see orderValidations). Move both
// formulas to the first remaining cell before excelize forgets the old one.
func (e *Editor) cutValidations(sheet string, dvs []*excelize.DataValidation, r grid.Range) error {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	own := ws.FieldByName("DataValidations")
	if own.IsNil() || own.Elem().FieldByName("DataValidation").Len() != len(dvs) {
		return fmt.Errorf("cannot identify the validations on %s to shorten them", sheet)
	}
	list := own.Elem().FieldByName("DataValidation")
	order := map[string]string{}
	var shifts []func()
	for i, dv := range dvs {
		rs := sqrefRanges(dv.Sqref)
		var left []grid.Range
		for _, x := range rs {
			left = append(left, subtract(x, r)...)
		}
		if len(left) == 0 {
			continue
		}
		sqref := sqrefOfRanges(left)
		order[cellsKey(sqref)] = sqref
		dr, dc := left[0].R1-rs[0].R1, left[0].C1-rs[0].C1
		if dr == 0 && dc == 0 {
			continue
		}
		for k, was := range dvFormulas(dv) {
			if now := formula.Shift(was, dr, dc); now != was {
				if strings.Count(now, "#REF!") > strings.Count(was, "#REF!") {
					return fmt.Errorf("shortening the validation on %s!%s would shift a reference off the sheet; clear the whole rule and set it again", sheet, dv.Sqref)
				}
				name := [2]string{"Formula1", "Formula2"}[k]
				text := list.Index(i).Elem().FieldByName(name).Elem().FieldByName("Content")
				shifts = append(shifts, func() { text.SetString(escapeXML(now)) })
			}
		}
	}
	for _, shift := range shifts {
		shift()
	}
	e.patches.dvOrder[sheet] = order
	return e.f.beside().DeleteDataValidation(sheet, r.String())
}

// cellsKey is the same for any two lists of ranges over the same cells,
// neither naming a cell twice.
func cellsKey(sqref string) string {
	rs := sqrefRanges(sqref)
	// Column by column, the runs of rows, joined where they touch.
	cols := map[int][]grid.Range{}
	for _, r := range rs {
		for c := r.C1; c <= r.C2; c++ {
			cols[c] = append(cols[c], grid.Range{R1: r.R1, C1: c, R2: r.R2, C2: c})
		}
	}
	var b strings.Builder
	for _, c := range slices.Sorted(maps.Keys(cols)) {
		runs := cols[c]
		slices.SortFunc(runs, func(a, b grid.Range) int { return cmp.Compare(a.R1, b.R1) })
		for i, r := range runs {
			if i > 0 && r.R1 <= runs[i-1].R2+1 {
				runs[i].R1, runs[i].R2 = runs[i-1].R1, max(r.R2, runs[i-1].R2)
				if i < len(runs)-1 {
					continue
				}
			} else if i > 0 {
				b.WriteString(runs[i-1].String() + " ")
			}
			if i == len(runs)-1 {
				b.WriteString(runs[i].String() + " ")
			}
		}
	}
	return b.String()
}

// validationsNow lists a sheet's validations as they stand, each rule's
// ranges in the order the file gave them.
func (e *Editor) validationsNow(sheet string) ([]*excelize.DataValidation, error) {
	dvs, err := e.f.beside().GetDataValidations(sheet)
	if err != nil {
		return nil, err
	}
	// excelize lists those of Excel 2010's extension after them: they stay
	// where they are (see x14Rule), and written again here would be there twice.
	if _, ws, perr := e.worksheetPart(sheet); perr == nil {
		n := 0
		if own := ws.FieldByName("DataValidations"); !own.IsNil() {
			list := own.Elem().FieldByName("DataValidation")
			n = list.Len()
			// GetDataValidations decodes some entities, but adding a
			// validation again (for example, when joining copies) takes
			// XML. Keep the original spelling until a formula changes.
			for i, dv := range dvs[:min(n, len(dvs))] {
				item := list.Index(i).Elem()
				if p := item.FieldByName("Formula1"); !p.IsNil() {
					dv.Formula1 = p.Elem().FieldByName("Content").String()
				}
				if p := item.FieldByName("Formula2"); !p.IsNil() {
					dv.Formula2 = p.Elem().FieldByName("Content").String()
				}
			}
		}
		dvs = dvs[:min(n, len(dvs))]
	}
	if order := e.patches.dvOrder[sheet]; err == nil && len(order) > 0 {
		for _, dv := range dvs {
			if sqref, ok := order[cellsKey(dv.Sqref)]; ok {
				dv.Sqref = sqref
			}
		}
	}
	return dvs, err
}

var (
	dvTag   = regexp.MustCompile(`(<dataValidation\b[^>]*?\ssqref=")([^"]*)(")`)
	xmSqref = regexp.MustCompile(`(<xm:sqref>)([^<]*)(</xm:sqref>)`)
)

// orderValidations gives the validations of a sheet's part, Excel 2010's
// among them, the order of ranges noted when they were cut.
func orderValidations(b []byte, order map[string]string) []byte {
	reorder := func(re *regexp.Regexp) func([]byte) []byte {
		return func(m []byte) []byte {
			g := re.FindSubmatch(m)
			sqref, ok := order[cellsKey(string(g[2]))]
			if !ok {
				return m
			}
			return slices.Concat(g[1], []byte(sqref), g[3])
		}
	}
	b = dvTag.ReplaceAllFunc(b, reorder(dvTag))
	return x14DvEl.ReplaceAllFunc(b, func(el []byte) []byte { return xmSqref.ReplaceAllFunc(el, reorder(xmSqref)) })
}

// ViewOptions are what sheets view changes; nil fields stay as they are.
type ViewOptions struct {
	Freeze    *grid.Range // the first cell that scrolls; A1 unfreezes
	Tab       *string     // RRGGBB, or "" to remove the colour
	Gridlines *bool
	Zoom      *int
	Hide      []grid.Range // whole rows or columns
	Show      []grid.Range
	Filter    *grid.Range // filter buttons on this range's first row
	NoFilter  bool        // remove the sheet's filter
	Active    bool
}

// ViewState is how a sheet shows.
type ViewState struct {
	Sheet      string   `json:"sheet"`
	Freeze     string   `json:"freeze,omitempty"` // the first cell that scrolls
	Tab        string   `json:"tab,omitempty"`
	Gridlines  bool     `json:"gridlines"`
	Zoom       int      `json:"zoom"`
	HiddenRows []string `json:"hidden_rows,omitempty"`
	HiddenCols []string `json:"hidden_cols,omitempty"`
	Filter     string   `json:"filter,omitempty"`
	Active     bool     `json:"active"`
}

// View changes how a sheet shows. Freeze, gridlines and filter are
// recorded, since fmt sets them too.
func (e *Editor) View(sheet string, o ViewOptions) error {
	defer func() { e.hid = true }()
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return err
	}
	f := e.f
	if o.Freeze != nil {
		if err := freeze(f.beside(), sheet, *o.Freeze); err != nil {
			return err
		}
		arg := "freeze"
		if o.Freeze.R1 == 1 && o.Freeze.C1 == 1 {
			arg = "nofreeze"
		}
		if _, err := addRecord(f.beside(), Record{Kind: "view", Sheet: sheet, Areas: []grid.Range{*o.Freeze}, Args: []string{arg}}); err != nil {
			return err
		}
	}
	if o.Tab != nil {
		if *o.Tab == "" {
			e.patches.noTabColor[sheet] = true
		} else {
			delete(e.patches.noTabColor, sheet)
			rgb := "FF" + *o.Tab
			if err := f.beside().SetSheetProps(sheet, &excelize.SheetPropsOptions{TabColorRGB: &rgb}); err != nil {
				return err
			}
		}
	}
	if o.Gridlines != nil {
		if err := f.beside().SetSheetView(sheet, 0, &excelize.ViewOptions{ShowGridLines: o.Gridlines}); err != nil {
			return err
		}
		arg := map[bool]string{true: "gridlines=on", false: "gridlines=off"}[*o.Gridlines]
		if _, err := addRecord(f.beside(), Record{Kind: "view", Sheet: sheet, Areas: []grid.Range{{R1: 1, C1: 1, R2: 1, C2: 1}}, Args: []string{arg}}); err != nil {
			return err
		}
	}
	if o.Zoom != nil {
		z := float64(*o.Zoom)
		if err := f.beside().SetSheetView(sheet, 0, &excelize.ViewOptions{ZoomScale: &z}); err != nil {
			return err
		}
	}
	if len(o.Hide)+len(o.Show) > 0 {
		e.rowsShown(sheet)
	}
	for _, r := range o.Hide {
		if err := setVisible(f, sheet, r, false); err != nil {
			return err
		}
		e.shows(sheet).lines(r, true)
	}
	for _, r := range o.Show {
		if err := setVisible(f, sheet, r, true); err != nil {
			return err
		}
		e.shows(sheet).lines(r, false)
	}
	if o.Filter != nil || o.NoFilter {
		if err := e.viewFilter(sheet, o.Filter); err != nil {
			return err
		}
		f = e.f
	}
	if o.Active {
		idx, err := f.GetSheetIndex(sheet)
		if err != nil {
			return err
		}
		f.beside().SetActiveSheet(idx)
		e.patches.selectTab = true
	}
	return nil
}

// buttons puts filter buttons on a range's first row, or takes the sheet's filter
// away when at is nil; which rows show stays.
func (e *Editor) buttons(sheet string, at *grid.Range) error {
	e.rowsShown(sheet)
	if at != nil {
		r := clip(*at, e.used(sheet)) // whole columns as far as they are used
		if r.Empty() || r.Rows() == 1 && r.Cols() == 1 {
			return fmt.Errorf("%s: a filter takes the header row and the rows under it, like A1:F200", at)
		}
		at = &r
	}
	if err := e.filter(sheet, at); err != nil {
		return err
	}
	e.shows(sheet).filter = grid.Range{}
	if at != nil {
		e.shows(sheet).filter = *at
	}
	return e.addRecord(filterRecord(sheet, at))
}

// filterRecord is the record's entry for filter buttons put on a range, or taken
// off the sheet when at is nil.
func filterRecord(sheet string, at *grid.Range) Record {
	if at == nil {
		return Record{Kind: "view", Sheet: sheet, Areas: []grid.Range{{R1: 1, C1: 1, R2: 1, C2: 1}}, Args: []string{"nofilter"}}
	}
	return Record{Kind: "view", Sheet: sheet, Areas: []grid.Range{*at}, Args: []string{"filter"}}
}

// freeze keeps the rows above and the columns left of a cell in view; A1
// unfreezes.
func freeze(f *excelize.File, sheet string, at grid.Range, selected ...excelize.Selection) error {
	if at.R1 == 1 && at.C1 == 1 {
		return f.SetPanes(sheet, &excelize.Panes{Selection: selected})
	}
	p := &excelize.Panes{Freeze: true, Selection: selected, XSplit: at.C1 - 1, YSplit: at.R1 - 1, TopLeftCell: grid.CellName(at.R1, at.C1)}
	switch {
	case p.XSplit > 0 && p.YSplit > 0:
		p.ActivePane = "bottomRight"
	case p.YSplit > 0:
		p.ActivePane = "bottomLeft"
	default:
		p.ActivePane = "topRight"
	}
	return f.SetPanes(sheet, p)
}

// setVisible hides or shows whole rows or columns.
func setVisible(f *sheetFile, sheet string, r grid.Range, visible bool) error {
	if r.R1 == 1 && r.R2 == grid.MaxRows {
		return f.SetColVisible(sheet, grid.ColName(r.C1)+":"+grid.ColName(r.C2), visible)
	}
	for row := r.R1; row <= r.R2; row++ {
		if err := f.SetRowVisible(sheet, row, visible); err != nil {
			return err
		}
	}
	return nil
}

// autoFilterOn is excelize's AutoFilter, with the name it defines written as
// Excel reads it, once: excelize leaves an apostrophe in a sheet's name single, and
// adds a second name beside one whose sheet it would write otherwise.
func autoFilterOn(f *excelize.File, sheet, at string) error {
	if err := f.AutoFilter(sheet, at, nil); err != nil || f.WorkBook.DefinedNames == nil {
		return err
	}
	const own = "_xlnm._FilterDatabase"
	index, err := f.GetSheetIndex(sheet)
	if err != nil {
		return err
	}
	names, had := f.WorkBook.DefinedNames, false
	for i := 0; i < len(names.DefinedName); i++ {
		n := &names.DefinedName[i]
		if n.Name != own || n.LocalSheetID == nil || *n.LocalSheetID != index {
			continue
		}
		if had {
			names.DefinedName = slices.Delete(names.DefinedName, i, i+1)
			i--
			continue
		}
		had = true
		if rest, ok := strings.CutPrefix(n.Data, "'"+sheet+"'!"); ok {
			n.Data = grid.QuoteSheet(sheet) + "!" + rest
		}
	}
	return nil
}

// filter puts filter buttons on a range's first row, or removes the
// sheet's filter when r is nil.
func (e *Editor) filter(sheet string, at *grid.Range) error {
	f := e.f
	if at == nil {
		e.patches.noFilter[sheet] = true
		for { // a file excelize saved may have two
			if err := f.beside().DeleteDefinedName(&excelize.DefinedName{Name: "_xlnm._FilterDatabase", Scope: sheet}); err != nil {
				if strings.Contains(err.Error(), "no defined name") {
					return nil
				}
				return err
			}
		}
	}
	r := *at
	for _, t := range e.tablesOn(sheet) {
		if !t.ref.Intersect(r).Empty() {
			return fmt.Errorf("%s overlaps Excel table %s, which has its own filter buttons", r, t)
		}
	}
	delete(e.patches.noFilter, sheet)
	if was, ok := e.patches.sorted[sheet]; ok {
		was.cols = nil // buttons alone, nothing chosen
		e.patches.sorted[sheet] = was
	}
	// AutoFilter replaces all sheet properties (tab colour, fit to page,
	// ...); put them back.
	props, err := f.beside().GetSheetProps(sheet)
	if err != nil {
		return err
	}
	if err := autoFilterOn(f.beside(), sheet, r.String()); err != nil {
		return err
	}
	return f.beside().SetSheetProps(sheet, &props)
}

// shown is what a sheet hides and filters now: as opened, and as View has
// changed it since.
type shown struct {
	rows, cols []grid.Run
	filter     grid.Range
}

func (e *Editor) shows(sheet string) *shown {
	v := e.views[sheet]
	if v == nil {
		v = &shown{}
		if s := e.wb.Sheet(sheet); s != nil {
			v.rows, v.cols, v.filter = slices.Clone(s.HiddenRows), slices.Clone(s.HiddenCols), s.Filter
		}
		if e.views == nil {
			e.views = map[string]*shown{}
		}
		e.views[sheet] = v
	}
	return v
}

// lines hides or shows whole rows or columns.
func (v *shown) lines(r grid.Range, hide bool) {
	runs, at := &v.rows, grid.Run{From: r.R1, To: r.R2}
	if r.R1 == 1 && r.R2 == grid.MaxRows {
		runs, at = &v.cols, grid.Run{From: r.C1, To: r.C2}
	}
	var out []grid.Run
	for _, h := range *runs {
		switch {
		case h.To < at.From-1 || h.From > at.To+1:
			out = append(out, h)
		case hide: // one run with those it meets
			at.From, at.To = min(at.From, h.From), max(at.To, h.To)
		default:
			if h.From < at.From {
				out = append(out, grid.Run{From: h.From, To: min(h.To, at.From-1)})
			}
			if h.To > at.To {
				out = append(out, grid.Run{From: max(h.From, at.To+1), To: h.To})
			}
		}
	}
	if hide {
		out = append(out, at)
	}
	slices.SortFunc(out, func(a, b grid.Run) int { return a.From - b.From })
	*runs = out
}

// ViewOf reports how a sheet shows.
func (e *Editor) ViewOf(sheet string) (ViewState, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return ViewState{}, err
	}
	f := e.f
	v := ViewState{Sheet: sheet, Gridlines: true, Zoom: 100}
	if p, err := f.beside().GetPanes(sheet); err == nil && p.Freeze && (p.XSplit > 0 || p.YSplit > 0) {
		v.Freeze = grid.CellName(p.YSplit+1, p.XSplit+1)
	}
	if props, err := f.beside().GetSheetProps(sheet); err == nil && props.TabColorRGB != nil && *props.TabColorRGB != "" && !e.patches.noTabColor[sheet] {
		c := *props.TabColorRGB
		v.Tab = "#" + c[max(len(c)-6, 0):]
	}
	if so, err := f.beside().GetSheetView(sheet, 0); err == nil {
		if so.ShowGridLines != nil {
			v.Gridlines = *so.ShowGridLines
		}
		if so.ZoomScale != nil && *so.ZoomScale > 0 {
			v.Zoom = int(*so.ZoomScale)
		}
	}
	s := e.shows(sheet)
	for _, h := range s.rows {
		v.HiddenRows = append(v.HiddenRows, runText(h, strconv.Itoa))
	}
	for _, h := range s.cols {
		v.HiddenCols = append(v.HiddenCols, runText(h, grid.ColName))
	}
	if s.filter.R1 > 0 && !e.patches.noFilter[sheet] {
		v.Filter = s.filter.String()
	}
	if idx, err := f.GetSheetIndex(sheet); err == nil {
		v.Active = idx == f.beside().GetActiveSheetIndex()
	}
	return v, nil
}

func runText(r grid.Run, name func(int) string) string {
	if r.From == r.To {
		return name(r.From)
	}
	return name(r.From) + ":" + name(r.To)
}

// restyleWritten lays the recorded styling over the cells this session
// wrote that were empty before: rows appended to a styled table get its
// look, as they would in Excel.
func (e *Editor) restyleWritten() error {
	if e.changed.Len() == 0 {
		return nil
	}
	recs := e.Records()
	if len(recs) == 0 {
		return nil
	}
	// Visit the written cells in row order, not a rectangle that can
	// extend all the way to XFD1048576 for one recorded column look.
	fresh := map[string][]cellKey{}
	for k := range e.changed.all() {
		if e.wasEmpty.has(k) && !e.blanks.has(k) {
			fresh[k.sheet] = append(fresh[k.sheet], k)
		}
	}
	for _, rec := range recs {
		cells := fresh[strings.ToLower(rec.Sheet)]
		if rec.Kind != "style" || len(cells) == 0 {
			continue
		}
		l, err := ParseLook(rec.Args)
		if err != nil || !l.CellStyle() {
			continue
		}
		sheet := rec.Sheet
		for _, r := range rec.Areas {
			if !r.OpenDown() {
				r = clip(r, e.used(sheet))
			}
			start, _ := slices.BinarySearchFunc(cells, r.R1, func(k cellKey, row int) int { return cmp.Compare(k.row, row) })
			for _, k := range cells[start:] {
				if k.row > r.R2 {
					break
				}
				if !r.Contains(k.row, k.col) {
					continue
				}
				id, err := e.styler().changedStyle(sheet, r, k.row, k.col, &l)
				if err != nil {
					return err
				}
				if id >= 0 {
					cell := grid.CellName(k.row, k.col)
					if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
						return err
					}
				}
			}
		}
	}
	return nil
}

// growRecords extends recorded ranges, conditional formats and data
// validations that end at a table's last data row over n rows appended
// below it.
func (e *Editor) growRecords(sheet string, body grid.Range, n int) error {
	for _, rec := range e.Records() {
		if !strings.EqualFold(rec.Sheet, sheet) && rec.Kind != "cond" {
			continue
		}
		areas, grew := append([]grid.Range{}, rec.Areas...), false
		for i, r := range areas {
			if strings.EqualFold(rec.Sheet, sheet) && r.R2 == body.R2 && r.C1 >= body.C1 && r.C2 <= body.C2 {
				areas[i].R2 += n
				grew = true
			}
		}
		changed := false
		if rec.Kind == "cond" { // its formulas, as the rule's below
			rec.Args = condFormulas(rec.Args, func(f string) string {
				g := formula.GrowRanges(f, rec.Sheet, sheet, body.R1, body.R2, body.R2+n, body.C1, body.C2)
				changed = changed || g != f
				return g
			})
		}
		if grew || changed {
			if err := e.setAreas(rec, areas); err != nil {
				return err
			}
		}
	}
	// Conditional formats and validations over the table's last row
	// reach the new ones.
	grow := lineEdit{
		place: func(r grid.Range) (grid.Range, bool) {
			if r.R2 == body.R2 && r.C1 >= body.C1 && r.C2 <= body.C2 {
				r.R2 += n
			}
			return r, true
		},
		first:   func(r grid.Range) (int, int) { return r.R1, r.C1 },
		rewrite: func(f string) string { return f },
	}
	for home, sec := range e.patches.conds {
		le := stay(grow.rewrite)
		if strings.EqualFold(home, sheet) {
			le = grow
		}
		le.grow = func(f string) string {
			return formula.GrowRanges(f, home, sheet, body.R1, body.R2, body.R2+n, body.C1, body.C2)
		}
		le.moveConds(sec, nil)
		sec.dropGone()
	}
	held, err := e.holdValidations(sheet)
	if err != nil {
		return err
	}
	return held.putBack(e, sheet, grow)
}

var (
	cfRuleTag  = regexp.MustCompile(`<(?:x14:)?cfRule\b[^>]*>`)
	priorityAt = regexp.MustCompile(` priority="(\d+)"`)
	bandRule   = regexp.MustCompile(`<formula>MOD\(ROW\(\)-\d+,2\)=1</formula>`)
)

// orderRules gives a sheet's conditional formats distinct priorities, with
// fmt's banding last so that a highlight wins over it. excelize numbers a
// new rule by the count of rules before it, which can repeat a number and
// puts it below banding. A sheet whose priorities are distinct with banding
// last is left as it is.
func orderRules(b []byte) []byte {
	type tag struct {
		at, end int
		prio    int
		band    bool
	}
	if !bytes.Contains(b, []byte("cfRule")) {
		return b
	}
	var tags []tag
	for _, loc := range cfRuleTag.FindAllIndex(b, -1) {
		m := priorityAt.FindSubmatch(b[loc[0]:loc[1]])
		if m == nil {
			continue
		}
		p, _ := strconv.Atoi(string(m[1]))
		end := loc[1] + 400
		if end > len(b) {
			end = len(b)
		}
		body := b[loc[1]:end]
		if i := strings.Index(string(body), "</cfRule>"); i >= 0 {
			body = body[:i]
		}
		tags = append(tags, tag{at: loc[0], end: loc[1], prio: p, band: bandRule.Match(body)})
	}
	if len(tags) == 0 {
		return b
	}
	seen := map[int]bool{}
	ok := true
	maxOther, minBand := 0, int(^uint(0)>>1)
	for _, t := range tags {
		if seen[t.prio] {
			ok = false
		}
		seen[t.prio] = true
		if t.band {
			minBand = min(minBand, t.prio)
		} else {
			maxOther = max(maxOther, t.prio)
		}
	}
	if ok && minBand > maxOther {
		return b
	}
	order := make([]int, len(tags))
	for i := range order {
		order[i] = i
	}
	sort.SliceStable(order, func(i, j int) bool {
		a, c := tags[order[i]], tags[order[j]]
		if a.band != c.band {
			return !a.band
		}
		return a.prio < c.prio
	})
	newPrio := make([]int, len(tags))
	for rank, i := range order {
		newPrio[i] = rank + 1
	}
	var out []byte
	last := 0
	for i, t := range tags {
		out = append(out, b[last:t.at]...)
		out = append(out, priorityAt.ReplaceAll(b[t.at:t.end], []byte(` priority="`+strconv.Itoa(newPrio[i])+`"`))...)
		last = t.end
	}
	return append(out, b[last:]...)
}

var tabColor = regexp.MustCompile(`<tabColor\b[^>]*/>|<tabColor\b[^>]*>\s*</tabColor>`)

// A LookRun is a block of cells with the same look.
type LookRun struct {
	Range string   `json:"range"`
	Look  []string `json:"look"` // style properties, as sheets style takes them
}

// Looks describes the looks of the cells of r, in blocks of equal look.
func (e *Editor) Looks(sheet string, r grid.Range) ([]LookRun, error) {
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return nil, err
	}
	r = clip(r, e.used(sheet))
	if r.Rows()*r.Cols() > 100000 {
		return nil, fmt.Errorf("%s has %d cells; show a smaller range", r, r.Rows()*r.Cols())
	}
	font, _ := e.f.beside().GetDefaultFont()
	memo := map[int][]string{}
	desc := func(row, col int) (string, error) {
		id, err := e.f.GetCellStyle(sheet, grid.CellName(row, col))
		if err != nil {
			return "", err
		}
		if _, ok := memo[id]; !ok {
			s, err := CellStyle(e.f.beside(), id)
			if err != nil {
				return "", err
			}
			if s.Font != nil && s.Font.ColorTheme != nil {
				s.Font.Color = excelize.ThemeColor(e.f.beside().GetBaseColor("", 0, s.Font.ColorTheme), s.Font.ColorTint)
			}
			memo[id] = describeStyle(s, font)
		}
		return strings.Join(memo[id], "\x00"), nil
	}
	// Runs along each row, then runs of rows with the same runs.
	type run struct {
		c1, c2 int
		d      string
	}
	var rows [][]run
	for row := r.R1; row <= r.R2; row++ {
		var rs []run
		for col := r.C1; col <= r.C2; col++ {
			d, err := desc(row, col)
			if err != nil {
				return nil, err
			}
			if n := len(rs); n > 0 && rs[n-1].d == d {
				rs[n-1].c2 = col
				continue
			}
			rs = append(rs, run{col, col, d})
		}
		rows = append(rows, rs)
	}
	var out []LookRun
	type open struct {
		r1, r2 int
		run
	}
	var blocks []open
	for i, rs := range rows {
		row := r.R1 + i
		for _, x := range rs {
			grown := false
			for j := range blocks {
				b := &blocks[j]
				if b.r2 == row-1 && b.c1 == x.c1 && b.c2 == x.c2 && b.d == x.d {
					b.r2, grown = row, true
					break
				}
			}
			if !grown {
				blocks = append(blocks, open{row, row, x})
			}
		}
	}
	sort.SliceStable(blocks, func(i, j int) bool {
		if blocks[i].r1 != blocks[j].r1 {
			return blocks[i].r1 < blocks[j].r1
		}
		return blocks[i].c1 < blocks[j].c1
	})
	for _, b := range blocks {
		look := []string{}
		if b.d != "" {
			look = strings.Split(b.d, "\x00")
		}
		out = append(out, LookRun{Range: grid.FormatRef(sheet, grid.Range{R1: b.r1, C1: b.c1, R2: b.r2, C2: b.c2}), Look: look})
	}
	return out, nil
}

// builtinFormats are the codes of Excel's built-in number formats.
var builtinFormats = map[int]string{1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
	12: "# ?/?", 13: "# ??/??", 14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
	20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm", 37: "#,##0_);(#,##0)", 38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)",
	40: "#,##0.00_);[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@"}

var borderNames = map[int]string{1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double", 7: "hair",
	8: "mediumDashed", 9: "dashDot", 10: "mediumDashDot", 11: "dashDotDot", 12: "mediumDashDotDot", 13: "slantDashDot"}

// describeStyle writes a style as sheets style properties, leaving out
// what a cell shows without a style.
func describeStyle(s *excelize.Style, defaultFont string) []string {
	var out []string
	hex := func(c string) string {
		c = strings.ToUpper(strings.TrimPrefix(c, "#"))
		if len(c) > 6 {
			c = c[len(c)-6:]
		}
		if c == "" {
			c = "000000" // a line without a colour: Excel's automatic one
		}
		return "#" + c
	}
	if f := s.Font; f != nil {
		if f.Bold {
			out = append(out, "bold")
		}
		if f.Italic {
			out = append(out, "italic")
		}
		if f.Underline != "" && f.Underline != "none" {
			out = append(out, "underline")
		}
		if f.Strike {
			out = append(out, "strike")
		}
		if f.Family != "" && !strings.EqualFold(f.Family, defaultFont) {
			out = append(out, "font="+f.Family)
		}
		if f.Size > 0 && f.Size != 11 {
			out = append(out, "size="+strconv.FormatFloat(f.Size, 'f', -1, 64))
		}
		if f.Color != "" && hex(f.Color) != "#000000" {
			out = append(out, "color="+hex(f.Color))
		}
	}
	if s.Fill.Type == "pattern" && s.Fill.Pattern == 1 && len(s.Fill.Color) > 0 {
		out = append(out, "fill="+hex(s.Fill.Color[0]))
	}
	switch {
	case s.CustomNumFmt != nil && *s.CustomNumFmt != "" && !strings.EqualFold(*s.CustomNumFmt, "general"):
		out = append(out, "format="+*s.CustomNumFmt)
	case s.NumFmt != 0:
		if code, ok := builtinFormats[s.NumFmt]; ok {
			out = append(out, "format="+code)
		} else {
			out = append(out, fmt.Sprintf("format=builtin:%d", s.NumFmt))
		}
	}
	if a := s.Alignment; a != nil {
		if a.Horizontal != "" && a.Horizontal != "general" {
			h := a.Horizontal
			if h == "centerContinuous" {
				h = "center-across"
			}
			out = append(out, "align="+h)
		}
		switch a.Vertical {
		case "", "bottom":
		case "center":
			out = append(out, "valign=middle")
		default:
			out = append(out, "valign="+a.Vertical)
		}
		if a.WrapText {
			out = append(out, "wrap")
		}
		if a.Indent > 0 {
			out = append(out, "indent="+strconv.Itoa(a.Indent))
		}
		if a.TextRotation != 0 {
			r := a.TextRotation
			if r > 90 {
				r = 90 - r
			}
			out = append(out, "rotate="+strconv.Itoa(r))
		}
	}
	sides := map[string]string{}
	for _, b := range s.Border {
		if b.Style > 0 && (b.Type == "top" || b.Type == "bottom" || b.Type == "left" || b.Type == "right") {
			sides[b.Type] = borderNames[b.Style] + ":" + hex(b.Color)
		}
	}
	if len(sides) == 4 && sides["top"] == sides["bottom"] && sides["top"] == sides["left"] && sides["top"] == sides["right"] {
		out = append(out, "border=all:"+sides["top"])
	} else {
		for _, side := range []string{"top", "bottom", "left", "right"} {
			if v, ok := sides[side]; ok {
				out = append(out, "border="+side+":"+v)
			}
		}
	}
	return out
}
