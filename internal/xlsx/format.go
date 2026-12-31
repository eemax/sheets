package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"math"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// FormatOptions control fmt.
type FormatOptions struct {
	Preset    style.Preset
	Sheets    []string   // only these sheets; empty means all
	Overrides []Override // forced column types
	DryRun    bool       // work out the result without writing
	// Reset drops the recorded styling (sheets style, cond and view) of
	// the formatted sheets instead of laying it over the house style.
	Reset bool
}

// Override forces the number format kind of a column.
type Override struct {
	Sheet  string // empty matches every sheet
	Column string // header text or column letters
	Format grid.Format
}

// FormatResult describes what fmt did, so agents can check the inference.
type FormatResult struct {
	Warnings []string         `json:"warnings,omitempty"`
	Sheets   []FormattedSheet `json:"sheets"`
	// Before and After are the file before and as formatted, for the
	// change report.
	Before  []byte         `json:"-"`
	After   []byte         `json:"-"`
	Results []ResultChange `json:"-"`
}

// FormattedSheet is the outcome for one sheet.
type FormattedSheet struct {
	Name    string           `json:"name"`
	Tables  []FormattedTable `json:"tables,omitempty"`
	Blocks  int              `json:"blocks,omitempty"` // regions without a header
	Notes   []string         `json:"notes,omitempty"`
	Used    string           `json:"-"` // the cells it went over
	Outside []string         `json:"-"` // blocks formatted apart from an inferred table
}

// FormattedTable lists the types fmt chose for a table's columns.
type FormattedTable struct {
	Range   string            `json:"range"`
	Total   bool              `json:"total_row,omitempty"`
	Columns []FormattedColumn `json:"columns"`
}

// FormattedColumn is one column's chosen format.
type FormattedColumn struct {
	Col    string `json:"col"`
	Header string `json:"header"`
	Type   string `json:"type"`
}

// Format restyles a workbook in place.
func Format(path string, opts FormatOptions) (*FormatResult, error) {
	data, err := readFile(path)
	if err != nil {
		return nil, err
	}
	fm, res, err := formatBytes(path, data, opts)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	defer fm.f.Close()
	if len(res.Sheets) == 0 && len(res.Warnings) > 0 {
		res.Before, res.After = data, data
		return res, nil
	}
	buf, err := serialize(fm.f, fm.patches)
	if err != nil {
		return nil, err
	}
	if buf, err = settleCharts(data, buf, nil, nil); err != nil {
		return nil, err
	}
	res.Before, res.After = data, buf
	if fm.hasStored {
		saved, err := ReadBytes(buf)
		if err != nil {
			return nil, err
		}
		res.Results = append(res.Results, lostResults(fm.wb, saved)...)
	}
	if opts.DryRun {
		return res, wouldSave(path, buf, nil)
	}
	return res, writeAtomic(path, buf)
}

// Report any result vouched for before restyling but not afterwards.
func lostResults(before, after *grid.Workbook) (lost []ResultChange) {
	for _, s := range before.Sheets {
		now := after.Sheet(s.Name)
		for _, at := range s.Formulas(lots) {
			r, c := at[0], at[1]
			was := before.AsRead(s, r, c, s.At(r, c))
			if was.Pending {
				continue
			}
			if now != nil {
				if v := now.At(r, c); v != nil && v.Formula != "" && !after.AsRead(now, r, c, v).Pending {
					continue
				}
			}
			lost = append(lost, ResultChange{Sheet: s.Name, Row: r, Col: c, Was: true, Before: valueOf(was), Why: "the formatted file has no current result for this formula"})
		}
	}
	return lost
}

// Check reports whether Format would change nothing.
func Check(path string, opts FormatOptions) (bool, *FormatResult, error) {
	data, err := readFile(path)
	if err != nil {
		return false, nil, err
	}
	base, err := OpenExcelize(data)
	if err != nil {
		return false, nil, fmt.Errorf("%s: %w", path, err)
	}
	defer base.Close()
	fm, res, err := formatBytes(path, data, opts)
	if err != nil {
		return false, nil, fmt.Errorf("%s: %w", path, err)
	}
	defer fm.f.Close()
	if len(res.Sheets) == 0 && len(res.Warnings) > 0 {
		return true, res, nil
	}
	if len(res.Results) > 0 {
		return false, res, nil
	}
	// The stamp is renewed the same way on both sides, so that it alone
	// is no difference.
	bp := newPatches()
	bp.blanks = fm.patches.blanks
	bp.advanced = fm.patches.advanced
	bp.opened = fm.patches.opened
	bp.legacyModes = fm.patches.legacyModes
	bp.stamp, bp.unsure = fm.patches.stamp, fm.patches.unsure
	before, err := serialize(base, bp)
	if err != nil {
		return false, nil, err
	}
	after, err := serialize(fm.f, fm.patches)
	if err != nil {
		return false, nil, err
	}
	same, err := samePackage(before, after)
	return same, res, err
}

// samePackage compares two xlsx packages part by part.
func samePackage(a, b []byte) (bool, error) {
	pa, err := parts(a)
	if err != nil {
		return false, err
	}
	pb, err := parts(b)
	if err != nil {
		return false, err
	}
	if len(pa) != len(pb) {
		return false, nil
	}
	for name, da := range pa {
		if db, ok := pb[name]; !ok || !bytes.Equal(da, db) {
			return false, nil
		}
	}
	return true, nil
}

func parts(data []byte) (map[string][]byte, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	out := map[string][]byte{}
	for _, zf := range zr.File {
		r, err := zf.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		out[zf.Name] = b
	}
	return out, nil
}

func formatBytes(path string, data []byte, opts FormatOptions) (*formatter, *FormatResult, error) {
	data = numberedSheets(withStyles(data))
	wb, layouts, stamped, err := parse(data)
	if err != nil {
		return nil, nil, err
	}
	if err := Damage(wb); err != nil {
		return nil, nil, err
	}
	for _, name := range opts.Sheets {
		if wb.Sheet(name) == nil {
			return nil, nil, wb.NoWorksheet(name)
		}
	}
	// Formatting changes entire columns, rules and the sheet view.
	// A sweep can safely skip the sheet, but not just the pivot cells.
	res := &FormatResult{}
	skipped := map[string]bool{}
	for _, s := range wb.Sheets {
		if len(s.Pivots) == 0 {
			continue
		}
		explicit := nameIn(s.Name, opts.Sheets)
		if len(opts.Sheets) > 0 && !explicit {
			continue
		}
		for _, o := range opts.Overrides {
			if strings.EqualFold(o.Sheet, s.Name) {
				explicit = true
			}
		}
		if explicit {
			return nil, nil, fmt.Errorf("%s holds the pivot table %s. Format another sheet with --sheet, or format this sheet in Excel", s.Name, s.Pivots[0].Name)
		}
		skipped[s.Name] = true
		for _, pv := range s.Pivots {
			res.Warnings = append(res.Warnings, fmt.Sprintf("skipped sheet %s because it holds the pivot table %s", s.Name, pv.Name))
		}
	}
	formatted := func(sheet string) bool {
		return !skipped[sheet] && (len(opts.Sheets) == 0 || nameIn(sheet, opts.Sheets))
	}
	// Infer types and widths on the values we will actually save. Use
	// check's results-only fix (including spills and its check that no
	// formula or current result changed), never its prefix edits.
	if wb.Resolver != nil && len(skipped) < len(wb.Sheets) {
		var fixed CheckResult
		if err := fix(path, data, wb, &fixed, false, 0); err != nil {
			return nil, nil, err
		}
		res.formulaResults(&fixed)
		if fixed.Data != nil {
			data = fixed.Data
			wb, layouts, stamped, err = parse(data)
			if err != nil {
				return nil, nil, err
			}
		}
	}
	// The record decides which conditional formats stay; the rest go
	// before excelize opens the file (see stripConds).
	recs, drop, err := rawRecords(data)
	if err != nil {
		return nil, nil, err
	}
	var keep []Record
	for _, rec := range recs {
		if formatted(rec.Sheet) && opts.Reset {
			drop = append(drop, rec.name)
			continue
		}
		keep = append(keep, rec)
	}
	data, found, err := stripConds(data, formatted, func(sheet, sqref string) bool { return recordedCond(keep, sheet, sqref) })
	if err != nil {
		return nil, nil, err
	}
	f, err := OpenExcelize(data)
	if err != nil {
		return nil, nil, err
	}
	fm := &formatter{
		f: f, wb: wb, p: opts.Preset, layouts: layouts, patches: newPatches(),
		styles: map[cellStyle]int{}, overrides: opts.Overrides, matched: make([]bool, len(opts.Overrides)),
		st: newStyler(plainFile(f)),
	}
	for _, s := range wb.Sheets {
		for _, at := range s.Formulas(lots) {
			r, c := at[0], at[1]
			f := formulaOf(wb, s, r, c, s.At(r, c))
			fm.hasStored = fm.hasStored || !f.pending
			fm.patches.keepBlank(f)
		}
	}
	fm.patches.noteAdvanced(wb)
	fm.patches.opened = data
	// Restyling changes no results: ones the stamp vouched for still
	// hold, so it is renewed for the restyled sheets.
	if stamped != nil {
		fm.patches.legacyModes = stamped.legacyModes
		fm.patches.stamp, fm.patches.unsure = true, stamped.unsure
	}
	fail := func(err error) (*formatter, *FormatResult, error) {
		f.Close()
		return nil, nil, err
	}
	if len(skipped) == 0 {
		if err := f.SetDefaultFont(fm.p.Font); err != nil {
			return fail(err)
		}
	}
	for _, rec := range keep {
		// A conditional format deleted since (in Excel, say) leaves its
		// entry behind.
		if rec.Kind == "cond" && formatted(rec.Sheet) && !onCells(found[rec.Sheet], rec.Areas) {
			drop = append(drop, rec.name)
			continue
		}
		fm.recs = append(fm.recs, rec)
	}
	if err := dropRecords(f, drop...); err != nil {
		return fail(err)
	}
	for _, s := range wb.Sheets {
		if !formatted(s.Name) {
			continue
		}
		fs, err := fm.sheet(s)
		if err != nil {
			return fail(fmt.Errorf("sheet %q: %w", s.Name, err))
		}
		if used := s.Used(); !used.Empty() {
			fs.Used = used.String()
		}
		res.Sheets = append(res.Sheets, fs)
	}
	for i, ok := range fm.matched {
		if !ok {
			return fail(fmt.Errorf("--as %s: no table column with that header or letter", opts.Overrides[i].Column))
		}
	}
	return fm, res, nil
}

func (res *FormatResult) formulaResults(fixed *CheckResult) {
	res.Warnings = append(res.Warnings, fixed.Warnings...)
	// As for check --fix, an error stored where nothing was known is
	// new, but replacing a placeholder isn't a value moved.
	replaced, first := 0, ""
	for _, c := range fixed.Changes {
		if c.Kind == "replaced" {
			if replaced == 0 {
				first = grid.FormatRef(c.Sheet, grid.Range{R1: c.Row, C1: c.Col, R2: c.Row, C2: c.Col})
			}
			replaced++
		}
		res.Results = append(res.Results, ResultChange{
			Sheet: c.Sheet, Row: c.Row, Col: c.Col, After: c.After,
			Now: c.After.Kind != grid.Empty, Reached: true, Why: c.Why,
		})
	}
	if replaced > 0 {
		res.Warnings = append(res.Warnings, fmt.Sprintf("fmt recomputes %s (including %s)", countOf(replaced, "stale result"), first))
	}
	// No result was known in these cells before or after. The change
	// report won't count them as new unknowns, but a stored value matters
	// to readers that don't calculate.
	for _, kept := range []bool{false, true} {
		n, example := 0, ""
		for _, u := range fixed.Unknown {
			if u.Stale && u.Kept == kept {
				if n == 0 {
					example = grid.FormatRef(u.Sheet, grid.Range{R1: u.Row, C1: u.Col, R2: u.Row, C2: u.Col}) + ": " + u.Why
				}
				n++
			}
		}
		if n > 0 {
			verb := "removes"
			if kept {
				verb = "keeps"
			}
			res.Warnings = append(res.Warnings, fmt.Sprintf("fmt %s %s (%s); recalculate in Excel", verb, countOf(n, "stale result"), example))
		}
	}
}

func nameIn(name string, list []string) bool {
	for _, n := range list {
		if strings.EqualFold(n, name) {
			return true
		}
	}
	return false
}

type formatter struct {
	hasStored bool
	f         *excelize.File
	wb        *grid.Workbook
	p         style.Preset
	layouts   map[string]*layout
	patches   *patches
	styles    map[cellStyle]int
	bandDxf   *int
	overrides []Override
	matched   []bool
	recs      []Record // recorded styling, laid over the house style
	st        *styler
}

// cellStyle is everything fmt sets on a cell; it doubles as the style cache
// key.
type cellStyle struct {
	numFmt  string
	bold    bool
	size    float64
	color   string
	fill    string
	align   string
	valign  string
	wrap    bool
	border  bool
	noLeft  bool // border on every side but these
	noRight bool
	topRule bool
}

func (fm *formatter) styleID(cs cellStyle) (int, error) {
	if id, ok := fm.styles[cs]; ok {
		return id, nil
	}
	st := &excelize.Style{Font: &excelize.Font{Family: fm.p.Font, Size: cs.size, Bold: cs.bold, Color: cs.color}}
	if cs.fill != "" {
		st.Fill = excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{cs.fill}}
	}
	if cs.border {
		top := excelize.Border{Type: "top", Color: fm.p.Border, Style: 1}
		if cs.topRule {
			// Medium weight so it wins over the thin border of the row above.
			top.Color, top.Style = fm.p.TotalBorder, 2
		}
		st.Border = []excelize.Border{top, {Type: "bottom", Color: fm.p.Border, Style: 1}}
		if !cs.noLeft {
			st.Border = append(st.Border, excelize.Border{Type: "left", Color: fm.p.Border, Style: 1})
		}
		if !cs.noRight {
			st.Border = append(st.Border, excelize.Border{Type: "right", Color: fm.p.Border, Style: 1})
		}
	}
	if cs.align != "" || cs.valign != "" || cs.wrap {
		st.Alignment = &excelize.Alignment{Horizontal: cs.align, Vertical: cs.valign, WrapText: cs.wrap}
	}
	if cs.numFmt != "" {
		code := cs.numFmt
		st.CustomNumFmt = &code
	}
	id, err := fm.f.NewStyle(st)
	if err != nil {
		return 0, err
	}
	fm.styles[cs] = id
	return id, nil
}

// bandStyle returns the conditional format used for banding, reusing an
// identical one already in the file so repeated runs do not pile them up.
func (fm *formatter) bandStyle() (int, error) {
	if fm.bandDxf != nil {
		return *fm.bandDxf, nil
	}
	want := strings.ToUpper(fm.p.BandFill)
	for i := 0; ; i++ {
		st, err := fm.f.GetConditionalStyle(i)
		if err != nil || st == nil {
			break
		}
		if st.Font == nil && len(st.Border) == 0 && st.CustomNumFmt == nil && st.NumFmt == 0 &&
			len(st.Fill.Color) == 1 && strings.HasSuffix(strings.ToUpper(st.Fill.Color[0]), want) {
			fm.bandDxf = &i
			return i, nil
		}
	}
	id, err := fm.f.NewConditionalStyle(&excelize.Style{Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{fm.p.BandFill}}})
	if err != nil {
		return 0, err
	}
	fm.bandDxf = &id
	return id, nil
}

// colFormat is the decision for one column.
type colFormat struct {
	fmt    grid.Format // Kind General: decide per cell
	plain  bool        // no thousands separator (ids, years)
	forced bool        // from --as: applies to every number in the column
	wrap   bool        // text too long for the widest column: wrap it
}

func (fm *formatter) decide(s *grid.Sheet, reg analyze.Region, col analyze.Column) colFormat {
	cf := colFormat{}
	kind, sym := col.Kind, col.Symbol
	switch col.Type {
	case "integer", "decimal", "currency", "percent", "date", "datetime", "time":
	default:
		kind = grid.General
	}
	for i, o := range fm.overrides {
		if o.Sheet != "" && !strings.EqualFold(o.Sheet, s.Name) {
			continue
		}
		plain := ""
		if reg.HeaderRow > 0 {
			plain = analyze.Label(fm.wb, s, reg.HeaderRow, col.Col)
		}
		name := strings.TrimSpace(o.Column)
		if col.Header != "" && strings.EqualFold(name, strings.TrimSpace(col.Header)) ||
			plain != "" && strings.EqualFold(name, strings.TrimSpace(plain)) ||
			strings.EqualFold(name, grid.ColName(col.Col)) {
			fm.matched[i] = true
			kind, cf.forced = o.Format.Kind, true
			if o.Format.Symbol != "" {
				sym = o.Format.Symbol
			}
		}
	}
	f := grid.Format{Kind: kind, Symbol: sym}
	switch kind {
	case grid.Integer:
		cf.plain = analyze.IDLike(col.Header) || col.Min >= 1900 && col.Max <= 2100 && col.Filled > 0 && !cf.forced
	case grid.Decimal:
		f.Decimals = decimalPlaces(col.Decimals, math.Max(math.Abs(col.Min), math.Abs(col.Max)))
	case grid.Currency:
		if col.Decimals > 0 {
			f.Decimals = 2
		}
	case grid.Percent:
		f.Decimals = min(col.Decimals, 2)
	case grid.Time:
		f.Decimals = timeSeconds(fm.wb, s, reg.Body, col.Col)
		f.Elapsed = col.Elapsed
	}
	cf.fmt = f
	return cf
}

// decimalPlaces shows two decimals, or up to four for small magnitudes
// (rates, ratios) where two would hide the value.
func decimalPlaces(needed int, magnitude float64) int {
	if magnitude < 10 {
		return min(max(needed, 2), 4)
	}
	return 2
}

func timeSeconds(wb *grid.Workbook, s *grid.Sheet, body grid.Range, col int) int {
	secs := 0
	s.Each(grid.Range{R1: body.R1, C1: col, R2: body.R2, C2: col}, func(_, _ int, c *grid.Cell) {
		if c.Kind == grid.Number && int(math.Round(c.Num*86400))%60 != 0 {
			secs = 1
		}
	})
	return secs
}

// numFormat picks the format for one numeric cell.
func (fm *formatter) numFormat(c *grid.Cell, cf colFormat) (grid.Format, bool) {
	own := fm.wb.FormatOf(c)
	f := cf.fmt
	switch {
	case cf.forced:
	case f.Kind == grid.General:
		f = own
		if f.Kind == grid.General || f.Kind == grid.TextFmt {
			f = grid.Format{Kind: grid.Integer}
			if c.Num != math.Trunc(c.Num) {
				f = grid.Format{Kind: grid.Decimal, Decimals: decimalPlaces(analyze.DecimalsNeeded(c.Num), math.Abs(c.Num))}
			}
		}
		return f, false
	case own.Kind != grid.General && own.Kind != f.Kind && !(isPlainNumber(own.Kind) && isPlainNumber(f.Kind)):
		// A minority cell with its own explicit kind keeps it.
		return own, false
	}
	return f, cf.plain
}

func isPlainNumber(k grid.FormatKind) bool { return k == grid.Integer || k == grid.Decimal }

// fill tracks the widest content of each column.
type widths map[int]float64

func (w widths) see(col int, v float64) {
	if v > w[col] {
		w[col] = v
	}
}

func (fm *formatter) sheet(s *grid.Sheet) (FormattedSheet, error) {
	out := FormattedSheet{Name: s.Name}
	used := s.Used()
	if used.Empty() {
		return out, nil
	}
	name := s.Name
	f := fm.f

	// Strip: cell, row and column styles. (Conditional formats are gone
	// already, but the ones sheets cond recorded.)
	lay := fm.layouts[name]
	// excelize joins adjacent equal widths when it writes the sheet.
	// Clearing column styles only afterwards leaves a boundary where
	// the styles differed, which disappears on the next fmt.
	if lay != nil {
		_, ws, err := worksheetIn(f, name)
		if err != nil {
			return out, err
		}
		if cols := ws.FieldByName("Cols"); !cols.IsNil() {
			list := cols.Elem().FieldByName("Col")
			for i := range list.Len() {
				list.Index(i).FieldByName("Style").SetInt(0)
			}
		}
	}
	if err := stripStyles(plainFile(f), name, lay); err != nil {
		return out, err
	}
	// Column styles are gone already. Removing them on output would
	// also remove any column defaults restored by replay.

	// Excel tables carry their own style and filter; a sheet filter
	// overlapping one makes the file invalid. Their regions only get number
	// formats and widths.
	inListObject := func(r grid.Range) string {
		if t := s.TableAt(r); t != nil {
			return t.Name
		}
		return ""
	}

	w := widths{}
	var tables []analyze.Region
	regions := analyze.Regions(fm.wb, s)
	for _, reg := range regions {
		lo := inListObject(reg.Range)
		switch {
		case lo != "":
			out.Notes = append(out.Notes, fmt.Sprintf("%s is Excel table %q: kept its table style, applied number formats and widths only", reg.Range, lo))
		case reg.IsTable():
			tables = append(tables, reg)
		default:
			out.Blocks++
		}
		ft, err := fm.region(s, reg, w, lo != "")
		if err != nil {
			return out, err
		}
		if reg.IsTable() || lo != "" {
			out.Tables = append(out.Tables, ft)
		}
	}

	// Other tables are named in the result. A block without a header
	// gets its own formatting too, but can look like more of this table.
	if out.Blocks > 0 {
		for _, t := range tables {
			if !slices.ContainsFunc(regions, func(r analyze.Region) bool {
				return r.Range.R1 > t.Range.R2 && r.Range.C1 <= t.Range.C2 && r.Range.C2 >= t.Range.C1 &&
					!r.IsTable() && !r.IsTitle && s.TableAt(r.Range) == nil
			}) {
				continue
			}
			below, n := t.Extent(nil).Below(s)
			if n == 0 {
				continue
			}
			all := t.Range
			all.R1, all.R2 = t.HeaderRow, below.R2
			note := fmt.Sprintf("%s stops at row %d. Rows with data in %s are formatted separately (%d)", grid.FormatRef(name, t.Range), t.Range.R2, below, n)
			if s.TableAt(all) == nil && !slices.ContainsFunc(tables, func(other analyze.Region) bool {
				return other.Range != t.Range && !other.Range.Intersect(all).Empty()
			}) {
				note += ". To include them in one table, give " + grid.FormatRef(name, all) + " to table add before fmt"
			}
			out.Outside = append(out.Outside, note)
		}
	}

	set := map[int]float64{}
	for col := used.C1; col <= used.C2; col++ {
		if v, ok := w[col]; ok {
			set[col] = math.Round(min(max(v+2, fm.p.MinWidth), fm.p.MaxWidth)*100) / 100
		}
	}
	if err := setColWidths(f, name, set); err != nil {
		return out, err
	}

	// One table: filter its header and freeze the rows above its data.
	panes := &excelize.Panes{}
	chosen := false // a filter someone chose something in stays as it is
	if s := fm.wb.Sheet(name); s != nil {
		chosen = s.FilterInUse()
	}
	if len(tables) == 1 {
		t := tables[0]
		ref := grid.Range{R1: t.HeaderRow, C1: t.Range.C1, R2: t.Body.R2, C2: t.Range.C2}
		// AutoFilter replaces all sheet properties (tab colour, fit to
		// page, ...); put them back.
		props, err := f.GetSheetProps(name)
		if err != nil {
			return out, err
		}
		if !chosen {
			if err := autoFilterOn(f, name, ref.String()); err != nil {
				return out, err
			}
		}
		if err := f.SetSheetProps(name, &props); err != nil {
			return out, err
		}
		if t.HeaderRow <= 10 {
			panes = &excelize.Panes{Freeze: true, YSplit: t.HeaderRow, TopLeftCell: grid.CellName(t.HeaderRow+1, 1), ActivePane: "bottomLeft"}
		}
	} else if lay != nil && !chosen {
		// No single table to filter: remove any filter left from before.
		fm.patches.noFilter[name] = true
		if err := f.DeleteDefinedName(&excelize.DefinedName{Name: "_xlnm._FilterDatabase", Scope: name}); err != nil && !strings.Contains(err.Error(), "no defined name") {
			return out, err
		}
	}
	if err := f.SetPanes(name, panes); err != nil {
		return out, err
	}
	if err := f.SetSheetDimension(name, grid.Range{R1: 1, C1: 1, R2: used.R2, C2: used.C2}.String()); err != nil {
		return out, err
	}
	show := fm.p.Gridlines
	if err := f.SetSheetView(name, 0, &excelize.ViewOptions{ShowGridLines: &show}); err != nil {
		return out, err
	}
	// Hyperlinks look like links, under recorded styling.
	for _, l := range s.Links {
		if err := lookLikeLink(fm.st, name, l.Row, l.Col); err != nil {
			return out, err
		}
	}
	n, err := fm.replay(name, used)
	if n > 0 {
		out.Notes = append(out.Notes, fmt.Sprintf("kept the recorded styling (%s; sheets style --list)", map[bool]string{true: "1 entry", false: fmt.Sprintf("%d entries", n)}[n == 1]))
	}
	return out, err
}

// replay lays a sheet's recorded styling over the house style: looks from
// sheets style, and the freeze, gridlines and filter of sheets view.
// Recorded conditional formats were kept in place. It returns how many
// entries it laid over.
func (fm *formatter) replay(sheet string, used grid.Range) (int, error) {
	f := fm.f
	n := 0
	for _, rec := range fm.recs {
		if !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		n++
		switch rec.Kind {
		case "style":
			l, err := ParseLook(rec.Args)
			if err != nil {
				continue // written by a later sheets; leave it be
			}
			for _, a := range rec.Areas {
				rows := clip(a, used)
				at := rows
				if a.OpenDown() && (l.CellStyle() || l.Width != 0) {
					at = a
				}
				if err := fm.st.apply(sheet, at, &l, &rows); err != nil {
					return n, fmt.Errorf("recorded styling %s %s: %w", rec.Ref, rec.Text(), err)
				}
			}
		case "view":
			if len(rec.Args) == 0 {
				continue
			}
			var err error
			switch rec.Args[0] {
			case "freeze":
				err = freeze(f, sheet, rec.Range())
			case "nofreeze":
				err = freeze(f, sheet, grid.Range{R1: 1, C1: 1, R2: 1, C2: 1})
			case "gridlines=on", "gridlines=off":
				on := rec.Args[0] == "gridlines=on"
				err = f.SetSheetView(sheet, 0, &excelize.ViewOptions{ShowGridLines: &on})
			case "filter", "nofilter":
				if s := fm.wb.Sheet(sheet); s != nil && s.FilterInUse() {
					break // as above
				}
				if rec.Args[0] == "nofilter" {
					fm.patches.noFilter[sheet] = true
					if err = f.DeleteDefinedName(&excelize.DefinedName{Name: "_xlnm._FilterDatabase", Scope: sheet}); err != nil && strings.Contains(err.Error(), "no defined name") {
						err = nil
					}
					break
				}
				delete(fm.patches.noFilter, sheet)
				var props excelize.SheetPropsOptions
				if props, err = f.GetSheetProps(sheet); err == nil {
					if err = autoFilterOn(f, sheet, rec.Range().String()); err == nil {
						err = f.SetSheetProps(sheet, &props)
					}
				}
			}
			if err != nil {
				return n, fmt.Errorf("recorded view %s: %w", rec.Text(), err)
			}
		}
	}
	return n, nil
}

func (fm *formatter) region(s *grid.Sheet, reg analyze.Region, w widths, listObject bool) (FormattedTable, error) {
	p := fm.p
	name := s.Name
	table := reg.IsTable() && !listObject
	cols := analyze.Profile(fm.wb, s, reg)
	cfs := make([]colFormat, len(cols))
	ft := FormattedTable{Range: reg.Range.String(), Total: reg.TotalRow > 0}
	for i, c := range cols {
		cfs[i] = fm.decide(s, reg, c)
	}
	// Overrides can change what formula columns compute from
	// (--as Price=currency makes =Units*Price currency too).
	fmts := make([]grid.Format, len(cfs))
	locked := make([]bool, len(cfs))
	for i, cf := range cfs {
		fmts[i], locked[i] = cf.fmt, cf.forced
	}
	for i, changed := range analyze.Propagate(s, cols, fmts, locked) {
		if !changed {
			continue
		}
		cfs[i].fmt, cfs[i].plain = fmts[i], false
		if fmts[i].Kind == grid.Currency && cols[i].Decimals > 0 {
			cfs[i].fmt.Decimals = 2
		}
	}
	wraps := false
	for i, c := range cols {
		if style.TextWidth(strings.Repeat("n", c.MaxLen))+2 > p.MaxWidth && c.Type != "empty" {
			cfs[i].wrap, wraps = true, true
		}
	}
	for i, c := range cols {
		if reg.IsTable() {
			t := c.Type
			if cfs[i].fmt.Kind != grid.General {
				t = cfs[i].fmt.Kind.String()
				if cfs[i].fmt.Kind == grid.Currency {
					t += " " + firstNonEmpty(cfs[i].fmt.Symbol, "$")
				}
			}
			ft.Columns = append(ft.Columns, FormattedColumn{Col: grid.ColName(c.Col), Header: c.Header, Type: t})
		}
	}
	set := func(row, col int, cs cellStyle) error {
		id, err := fm.styleID(cs)
		if err != nil {
			return err
		}
		cell := grid.CellName(row, col)
		return fm.f.SetCellStyle(name, cell, cell, id)
	}

	// Title rows, or a title standing on its own above a table.
	titleRows := reg.TitleRows
	if reg.IsTitle {
		titleRows = 1
	}
	for r := reg.Range.R1; r < reg.Range.R1+titleRows; r++ {
		var err error
		s.Each(grid.Range{R1: r, C1: reg.Range.C1, R2: r, C2: reg.Range.C2}, func(row, col int, _ *grid.Cell) {
			if err == nil {
				err = set(row, col, cellStyle{bold: true, size: p.TitleSize, color: p.TitleColor})
			}
		})
		if err != nil {
			return ft, err
		}
	}

	// Header row.
	if reg.HeaderRow > 0 && !listObject {
		filter := 0.0
		if table {
			filter = 3 // room for the filter button
		}
		for _, c := range cols {
			// Left-aligned, every column: the filter button sits at the
			// right edge of the cell, and the width leaves it room.
			if err := set(reg.HeaderRow, c.Col, cellStyle{bold: true, size: p.Size, color: p.HeaderFont, fill: p.HeaderFill, align: "left", valign: "center", border: true}); err != nil {
				return ft, err
			}
			w.see(c.Col, style.TextWidth(analyze.Label(fm.wb, s, reg.HeaderRow, c.Col))*1.1+filter)
		}
		// A group row (Q1 over Units, Revenue) looks like the header, each
		// label centred across the empty cells after it that it groups,
		// with no borders inside the group. Merged labels centre already.
		if reg.GroupRow > 0 {
			r := reg.GroupRow
			label := 0 // column of the label the empty cells belong to
			empty := func(col int) bool { c := s.At(r, col); return c == nil || c.IsEmpty() }
			for col := reg.Range.C1; col <= reg.Range.C2; col++ {
				cs := cellStyle{bold: true, size: p.Size, color: p.HeaderFont, fill: p.HeaderFill, align: "center", valign: "center", border: true}
				if !empty(col) {
					label = col
				}
				if inMerge(s, r, col) {
					label = 0
				}
				grouped := label > 0 && col+1 <= reg.Range.C2 && empty(col+1) && !inMerge(s, r, col+1)
				if label > 0 && (col > label || grouped) {
					cs.align = "centerContinuous"
					cs.noLeft = col > label
					cs.noRight = grouped
				}
				if err := set(r, col, cs); err != nil {
					return ft, err
				}
			}
		}
	}

	if reg.IsTitle {
		return ft, nil
	}

	// Body and total rows, one column at a time in runs of equal style.
	last := reg.Body.R2
	if reg.TotalRow > 0 {
		last = reg.TotalRow
	}
	for i, colInfo := range cols {
		col := colInfo.Col
		runStart, runID := 0, -1
		flush := func(end int) error {
			if runID < 0 {
				return nil
			}
			return fm.f.SetCellStyle(name, grid.CellName(runStart, col), grid.CellName(end, col), runID)
		}
		for row := reg.Body.R1; row <= last; row++ {
			cs, styled, width := fm.bodyCell(s, row, col, cfs[i], table, row == reg.TotalRow)
			if styled && wraps {
				cs.valign = "top"
				cs.wrap = cfs[i].wrap
			}
			if width > 0 && (table || s.RowLen(row) > 0 && rowCells(s, row, reg.Range) > 1) {
				w.see(col, width)
			}
			id := -1
			if styled {
				var err error
				if id, err = fm.styleID(cs); err != nil {
					return ft, err
				}
			}
			if id != runID {
				if err := flush(row - 1); err != nil {
					return ft, err
				}
				runStart, runID = row, id
			}
		}
		if err := flush(last); err != nil {
			return ft, err
		}
	}

	// Banding on data rows, by conditional format so it survives sorting.
	if table && p.BandFill != "" && reg.Body.Rows() >= 2 {
		dxf, err := fm.bandStyle()
		if err != nil {
			return ft, err
		}
		rule := []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: fmt.Sprintf("MOD(ROW()-%d,2)=1", reg.Body.R1), Format: &dxf}}
		if on := fm.banded(name, reg.Body); len(on) > 0 {
			if err := fm.f.SetConditionalFormat(name, sqrefOfRanges(on), rule); err != nil {
				return ft, err
			}
		}
	}
	return ft, nil
}

// banded are the cells of a table's data the banding goes on: not those taken
// out of it (sheets cond --clear).
func (fm *formatter) banded(sheet string, body grid.Range) []grid.Range {
	var out []grid.Range
	for _, rec := range fm.recs {
		if rec.Kind == unbanded && strings.EqualFold(rec.Sheet, sheet) {
			out = append(out, rec.Areas...)
		}
	}
	return lessCells([]grid.Range{body}, out)
}

func rowCells(s *grid.Sheet, row int, r grid.Range) int {
	n := 0
	s.Each(grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}, func(int, int, *grid.Cell) { n++ })
	return n
}

// bodyCell computes the style of a data or total cell and the width of its
// content.
func (fm *formatter) bodyCell(s *grid.Sheet, row, col int, cf colFormat, table, total bool) (cellStyle, bool, float64) {
	p := fm.p
	cs := cellStyle{size: p.Size, border: table, bold: total, topRule: total}
	c := fm.wb.Value(s, row, col)
	if c == nil || c.IsEmpty() {
		return cs, table, 0
	}
	width := 0.0
	switch c.Kind {
	case grid.Number:
		f, plain := fm.numFormat(c, cf)
		cs.numFmt, width = numberLook(c.Num, f, plain, fm.wb.Date1904)
	case grid.Text, grid.Error:
		width = style.TextWidth(c.Text)
	case grid.Bool:
		width = 5
	}
	if total {
		width *= 1.1
	}
	if p.InputColor != "" {
		switch {
		case c.Formula != "" && formula.CrossSheet(c.Formula):
			cs.color = p.LinkColor
		case c.Formula != "":
			cs.color = p.FormulaColor
		case c.Kind == grid.Number:
			cs.color = p.InputColor
		}
	}
	return cs, true, width
}

// Give a nonzero value that would show as zero more places, for that
// cell alone. Beyond eight, use an exponent rather than a long row of
// zeros. Keep the unit, including the scaling of a percentage.
func numberLook(v float64, f grid.Format, plain, date1904 bool) (string, float64) {
	if v != 0 && f.Kind.IsNumeric() {
		m := math.Abs(v)
		if f.Kind == grid.Percent {
			m *= 100
		}
		if m < .5*math.Pow10(-f.Decimals) {
			if f.Kind == grid.Integer {
				f.Kind = grid.Decimal
			}
			if m < 1e-8 {
				f.Decimals = 2
				digits := "#,##0.00"
				if plain || f.Kind == grid.Percent {
					digits = "0.00"
				}
				code := strings.ReplaceAll(style.NumFmt(f, plain), digits, "0.00E+00")
				return code, style.TextWidth(engine.FormatNumber(v, code, date1904))
			}
			f.Decimals = max(analyze.DecimalsNeeded(m), int(math.Ceil(-math.Log10(m))))
		}
	}
	return style.NumFmt(f, plain), float64(len([]rune(style.Render(v, f, plain, date1904))))
}

func firstNonEmpty(a, b string) string {
	if a != "" {
		return a
	}
	return b
}

// inMerge reports whether a cell is part of a merged area.
func inMerge(s *grid.Sheet, r, c int) bool {
	for _, m := range s.Merges {
		if m.Contains(r, c) {
			return true
		}
	}
	return false
}

// onCells tells whether a list of conditional format ranges holds areas.
func onCells(sqrefs []string, areas []grid.Range) bool {
	for _, sq := range sqrefs {
		if rs := sqrefRanges(sq); len(rs) > 0 && sameCells(rs, areas) {
			return true
		}
	}
	return false
}
