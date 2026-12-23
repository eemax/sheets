package xlsx

import (
	"fmt"
	"reflect"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Cells put in or taken out in a table's columns alone, for its total row and
// a header row it gets: what stands below moves down or up, what stands beside
// it stays, as Excel does. The sideways twin of shiftCells.

// band is columns c1..c2 of a sheet, from row at on.
type band struct {
	sheet      string
	c1, c2, at int
	own        string // the table whose cells they are, "" for none
}

func (b band) area() grid.Range {
	return grid.Range{R1: b.at, C1: b.c1, R2: grid.MaxRows, C2: b.c2}
}

// checkBand refuses a move of the cells of a band that cannot be made as
// Excel would, before anything is changed. what says why they move.
func (e *Editor) checkBand(b band, what string) error {
	area := b.area()
	refuse := func(why string, args ...any) error {
		return fmt.Errorf("%s moves the cells below it, in columns %s:%s, and %s; nothing was changed", what, grid.ColName(b.c1), grid.ColName(b.c2), fmt.Sprintf(why, args...))
	}
	crosses := func(r grid.Range) bool { return !r.Intersect(area).Empty() && !within([]grid.Range{r}, area) }
	for _, o := range e.tablesOn(b.sheet) {
		if o.name != b.own && crosses(o.ref) {
			return refuse("part of Excel table %s stands there", o)
		}
	}
	ms, err := e.f.GetMergeCells(b.sheet)
	if err != nil {
		return err
	}
	for _, m := range ms {
		if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil && crosses(r) {
			return &CannotDo{refuse("%s is merged across them: unmerge it first", r).Error(), fmt.Sprintf("sheets style %s unmerge", cliRange(b.sheet, r))}
		}
	}
	for _, r := range e.arraysOn(b.sheet) {
		if !r.Intersect(area).Empty() {
			return refuse("%s holds an array formula (entered with Ctrl+Shift+Enter)", r)
		}
	}
	spills := e.spillsOn(b.sheet)
	for _, a := range inOrder(spills) {
		if r := spills[a]; !r.Intersect(area).Empty() {
			return refuse("the dynamic array formula in %s fills %s", grid.CellName(a[0], a[1]), r)
		}
	}
	if s := e.wb.Sheet(b.sheet); s != nil && s.Filter.R1 > 0 && !e.patches.noFilter[b.sheet] && !s.Filter.Intersect(area).Empty() {
		return refuse("the sheet's filter is over %s", s.Filter)
	}
	// A rule over cells that move and cells that stay is split, which is
	// right only when nothing it says depends on where a cell stands.
	rule := func(sqref string) (grid.Range, bool) {
		for _, r := range sqrefRanges(sqref) {
			if !r.Intersect(area).Empty() && (r.C1 < b.c1 || r.C2 > b.c2) {
				return r, true
			}
		}
		return grid.Range{}, false
	}
	// What Excel does with such a rule has not been asked (docs/deferred.md).
	across := func(what, command string, r, clear grid.Range) error {
		return &CannotDo{refuse("%s over %s covers cells beside them too, and its formula reads cells by their address: it cannot hold for both. Take it off and add it again after, once for these columns and once for those beside (the command takes off every "+strings.TrimPrefix(what, "a ")+" there)", what, r).Error(),
			fmt.Sprintf("sheets %s %s --clear", command, cliRange(b.sheet, clear))}
	}
	if sec := e.patches.conds[b.sheet]; sec != nil {
		sec.each(func(el []byte) []byte {
			withSqref(el, func(sq string) string {
				if r, ok := rule(sq); ok && err == nil && refersTo(el) {
					clear := r
					for _, o := range sqrefRanges(sq) {
						clear = clear.Union(o)
					}
					err = across("a conditional format", "cond", r, clear)
				}
				return sq
			})
			return el
		})
	}
	for _, rec := range e.Records() {
		if rec.Kind == "cond" && strings.EqualFold(rec.Sheet, b.sheet) && err == nil {
			if r, ok := rule(sqrefOfRanges(rec.Areas)); ok {
				err = &CannotDo{refuse("a conditional format over %s, which sheets keeps through fmt, covers cells beside them too: remove it, and add it again after", r).Error(), fmt.Sprintf("sheets cond %s --clear", cliRange(b.sheet, r))}
			}
		}
	}
	dvs, dverr := e.f.GetDataValidations(b.sheet)
	if dverr != nil {
		return dverr
	}
	for _, dv := range dvs {
		if r, ok := rule(dv.Sqref); ok && err == nil && (formula.HasRelativeRefs(unescapeXML(dv.Formula1)) || formula.HasRelativeRefs(unescapeXML(dv.Formula2))) {
			err = across("a validation", "validate", r, r)
		}
	}
	if err != nil {
		return err
	}
	if part, rerr := e.sheetPart(b.sheet); rerr == nil {
		for _, el := range x14DvEl.FindAll(part, -1) {
			withSqref(el, func(sq string) string {
				if r, ok := rule(sq); ok && err == nil {
					err = across("a validation", "validate", r, r)
				}
				return sq
			})
		}
	}
	return err
}

// shiftSaid is shiftBand, with what it moved in the result: a person sees
// only the table they asked about.
func (e *Editor) shiftSaid(b band, n int, res *TableChange) error {
	first := b.at
	if n < 0 { // the row that goes
		first++
	}
	last := e.used(b.sheet).R2
	filled := func(row int) bool {
		for c := b.c1; c <= b.c2; c++ {
			if e.contentNow(b.sheet, row, c) {
				return true
			}
		}
		return false
	}
	for ; last >= first && !filled(last); last-- {
	}
	for ; first < last && !filled(first); first++ {
	}
	if first <= last {
		from := grid.Range{R1: first, C1: b.c1, R2: last, C2: b.c2}
		to := grid.Range{R1: first + n, C1: b.c1, R2: last + n, C2: b.c2}
		res.Moved = append(res.Moved, MovedCells{grid.FormatRef(b.sheet, from), to.String(), e.besideBand(b, from, n, filled)})
	}
	return e.shiftBand(b, n)
}

// besideBand gives the cells that stay beside cells of a band that move by n
// from the rows of r, where that parts them; none where more of them are
// together after.
func (e *Editor) besideBand(b band, r grid.Range, n int, filled func(row int) bool) string {
	was, now := grid.Range{}, 0
	rows := 0
	for row := r.R1; row <= r.R2; row++ {
		if !filled(row) {
			continue
		}
		if at := e.besideRow(b, row); at.R1 > 0 {
			if rows++; rows == 1 {
				was = at
			} else {
				was = was.Union(at)
			}
		}
		if e.besideRow(b, row+n).R1 > 0 {
			now++
		}
	}
	if rows == 0 || now > rows {
		return ""
	}
	return was.String()
}

// besideRow are the filled cells next to a band in a row, on both its sides.
func (e *Editor) besideRow(b band, row int) (out grid.Range) {
	last := e.used(b.sheet).C2
	for _, side := range []struct{ edge, step int }{{b.c1, -1}, {b.c2, 1}} {
		end := side.edge
		for c := side.edge + side.step; c >= 1 && c <= last && e.contentNow(b.sheet, row, c); c += side.step {
			end = c
		}
		if end == side.edge {
			continue
		}
		at := grid.Range{R1: row, C1: min(end, side.edge+side.step), R2: row, C2: max(end, side.edge+side.step)}
		if out.R1 == 0 {
			out = at
		} else {
			out = out.Union(at)
		}
	}
	return out
}

// shiftBand puts n rows of cells in at the band's first row, or takes the -n
// rows of cells from there out, with all that refers to them.
func (e *Editor) shiftBand(b band, n int) error {
	rewrite := func(f, home string) string { return formula.InsertCellsDown(f, home, b.sheet, b.c1, b.c2, b.at, n) }
	last := b.at - n - 1 // the last row that goes
	if n < 0 {
		rewrite = func(f, home string) string { return formula.DeleteCellsUp(f, home, b.sheet, b.c1, b.c2, b.at, last) }
	}
	// Rules reaching past the columns first part into what moves and what
	// stays.
	split := func(sq string) string {
		var out []string
		for _, part := range strings.Fields(sq) {
			r, err := grid.ParseRange(strings.ReplaceAll(part, "$", ""))
			if err != nil || r.R2 < b.at || r.C2 < b.c1 || r.C1 > b.c2 || r.C1 >= b.c1 && r.C2 <= b.c2 {
				out = append(out, part)
				continue
			}
			if r.C1 < b.c1 {
				out = append(out, grid.Range{R1: r.R1, C1: r.C1, R2: r.R2, C2: b.c1 - 1}.String())
			}
			out = append(out, grid.Range{R1: r.R1, C1: max(r.C1, b.c1), R2: r.R2, C2: min(r.C2, b.c2)}.String())
			if r.C2 > b.c2 {
				out = append(out, grid.Range{R1: r.R1, C1: b.c2 + 1, R2: r.R2, C2: r.C2}.String())
			}
		}
		return strings.Join(out, " ")
	}
	if err := e.splitRules(b.sheet, split); err != nil {
		return err
	}
	ms, err := e.f.GetMergeCells(b.sheet)
	if err != nil {
		return err
	}
	var merged []grid.Range
	for _, m := range ms {
		if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil && within([]grid.Range{r}, b.area()) {
			merged = append(merged, r)
			if err := e.f.UnmergeCell(b.sheet, m.GetStartAxis(), m.GetEndAxis()); err != nil {
				return err
			}
		}
	}
	moved := func(r, c int) (int, int, bool) {
		switch {
		case c < b.c1 || c > b.c2 || r < b.at:
		case n < 0 && r <= last:
			return 0, 0, false
		default:
			r += n
		}
		return r, c, true
	}
	err = e.relines(b.sheet, false, false, nil, rewrite,
		func(rg grid.Range) bool {
			if rg.C1 > b.c2 || rg.C2 < b.c1 {
				return false
			}
			if rg.C1 < b.c1 || rg.C2 > b.c2 {
				return rg.R2 >= b.at // it stays, and cells it reads come or go
			}
			return rg.R1 < b.at && b.at <= rg.R2 || n < 0 && rg.R1 <= last && b.at <= rg.R2
		},
		moved,
		func() error { return e.slideBand(b, n) })
	if err != nil {
		return err
	}
	for _, r := range merged {
		if n < 0 && r.R1 <= last {
			r.R1, r.R2 = b.at, max(r.R2+n, b.at-1)
			if r.R1 == r.R2 && r.C1 == r.C2 || r.R2 < r.R1 {
				continue
			}
		} else {
			r.R1, r.R2 = r.R1+n, r.R2+n
		}
		if err := e.f.MergeCell(b.sheet, grid.CellName(r.R1, r.C1), grid.CellName(r.R2, r.C2)); err != nil {
			return err
		}
	}
	e.dropMerges()
	e.shiftExtent(b.sheet, func(r grid.Range) grid.Range {
		if n > 0 {
			r.R2 += n
		}
		return r
	})
	e.recordOp(LineOp{Sheet: b.sheet, At: b.at, N: n, C1: b.c1, C2: b.c2})
	e.moveDrawnBand(b, n)
	return nil
}

// splitRules rewrites what conditional formats, validations and recorded
// styling of a sheet cover.
func (e *Editor) splitRules(sheet string, split func(string) string) error {
	splitEl := func(el []byte) []byte { return withSqref(el, split) }
	if sec := e.patches.conds[sheet]; sec != nil {
		sec.each(splitEl)
	}
	e.x14Rule(func(home string) func([]byte) []byte {
		if !strings.EqualFold(home, sheet) {
			return nil
		}
		return splitEl
	})
	held, err := e.holdValidations(sheet)
	if err != nil {
		return err
	}
	for _, dv := range held {
		dv.Sqref = split(dv.Sqref)
	}
	if err := held.putBack(e, sheet, stay(func(f string) string { return f })); err != nil {
		return err
	}
	for _, rec := range e.Records() {
		if rec.Kind != "style" && rec.Kind != unbanded || !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		var areas []grid.Range
		for _, a := range rec.Areas {
			areas = append(areas, sqrefRanges(split(a.String()))...)
		}
		if len(areas) != len(rec.Areas) {
			if err := setAreas(e.f, rec, areas); err != nil {
				return err
			}
		}
	}
	return nil
}

// slideBand moves the cells themselves, whole, and the links on them (see
// slide).
func (e *Editor) slideBand(b band, n int) error {
	ws, err := e.worksheet(b.sheet)
	if err != nil {
		return err
	}
	list := func() reflect.Value { return ws.FieldByName("SheetData").FieldByName("Row") }
	at := map[int]int{} // row number → place in the list
	last := 0
	index := func() {
		for i := range list().Len() {
			r := int(list().Index(i).FieldByName("R").Int())
			at[r] = i
			if r > last && list().Index(i).FieldByName("C").Len() >= b.c1 {
				last = r
			}
		}
	}
	index()
	// cell is the cell as held, its row's look its own; invalid for none.
	cell := func(row, col int) (reflect.Value, bool) {
		i, ok := at[row]
		if !ok {
			return reflect.Value{}, false
		}
		cells := list().Index(i).FieldByName("C")
		if col > cells.Len() {
			return reflect.Value{}, false
		}
		return cells.Index(col - 1), true
	}
	whole := func(row int) int {
		if i, ok := at[row]; ok {
			return int(list().Index(i).FieldByName("S").Int())
		}
		return 0
	}
	put := func(from, to int) error {
		for col := b.c1; col <= b.c2; col++ {
			src, has := cell(from, col)
			if _, ok := cell(to, col); !ok {
				if !has {
					continue
				}
				if err := e.f.SetCellDefault(b.sheet, grid.CellName(to, col), ""); err != nil {
					return err
				}
				index()
				src, has = cell(from, col)
			}
			dst, _ := cell(to, col)
			c := reflect.New(dst.Type()).Elem()
			style := whole(from)
			if has {
				c.Set(src)
				if s := int(src.FieldByName("S").Int()); s != 0 {
					style = s
				}
			}
			if style == 0 && whole(to) != 0 {
				style = e.xfsNow().plain()
			}
			if style != 0 && c.FieldByName("S").Int() == 0 {
				c.FieldByName("S").SetInt(int64(style))
			}
			c.FieldByName("R").SetString(grid.CellName(to, col))
			dst.Set(c)
		}
		return nil
	}
	if n > 0 {
		for r := last; r >= b.at; r-- {
			if err := put(r, r+n); err != nil {
				return err
			}
		}
		for r := b.at; r < b.at+n; r++ {
			if err := put(0, r); err != nil { // row 0 holds nothing
				return err
			}
		}
	} else {
		for r := b.at; r <= last; r++ {
			if err := put(r-n, r); err != nil {
				return err
			}
		}
	}
	links := ws.FieldByName("Hyperlinks")
	if links.IsNil() {
		return nil
	}
	refs := links.Elem().FieldByName("Hyperlink")
	kept := reflect.MakeSlice(refs.Type(), 0, refs.Len())
	for i := range refs.Len() {
		ref := refs.Index(i).FieldByName("Ref")
		text := formula.InsertCellsDown(ref.String(), b.sheet, b.sheet, b.c1, b.c2, b.at, n)
		if n < 0 {
			text = formula.DeleteCellsUp(ref.String(), b.sheet, b.sheet, b.c1, b.c2, b.at, b.at-n-1)
		}
		if strings.Contains(text, "#REF!") {
			continue
		}
		ref.SetString(text)
		kept = reflect.Append(kept, refs.Index(i))
	}
	refs.Set(kept)
	if kept.Len() == 0 {
		links.Set(reflect.Zero(links.Type()))
	}
	return nil
}

// Refused is a move of a table's own cells that cannot be made; nothing was
// changed by it.
type Refused struct{ err error }

func (r *Refused) Error() string { return r.err.Error() }
func (r *Refused) Unwrap() error { return r.err }

// tableBand is the cells of a table's columns, all, from row at on, where they
// can move as Excel moves them; all is the table's range.
func (e *Editor) tableBand(sheet string, all grid.Range, at int, what string) (band, *tableNow, error) {
	b := band{sheet: sheet, c1: all.C1, c2: all.C2, at: at}
	var own *tableNow
	for _, t := range e.tablesOn(sheet) {
		if !t.ref.Intersect(all).Empty() {
			b.own, own = t.name, &t
		}
	}
	if s := e.wb.Sheet(sheet); s != nil && (len(s.HiddenRows) > 0 || e.shown[strings.ToLower(sheet)]) {
		wb, err := e.stateNow()
		if err != nil {
			return b, nil, err
		}
		for _, run := range wb.Sheet(sheet).HiddenRows {
			if run.To >= at {
				return b, nil, &Refused{fmt.Errorf("%s moves the cells below it in columns %s:%s alone, and row %d is hidden: show the rows first (clear the filter that hides them, or unfold them); nothing was changed",
					what, grid.ColName(b.c1), grid.ColName(b.c2), max(run.From, at))}
			}
		}
	}
	if err := e.checkBand(b, what); err != nil {
		return b, nil, &Refused{err}
	}
	return b, own, nil
}

// InsertTableRows puts n empty rows in before row at of a table, in its own
// columns alone, as Excel does: what stands beside it stays. all is the table's
// range, of an Excel table or not.
func (e *Editor) InsertTableRows(sheet string, all grid.Range, at, n int) error {
	b, _, err := e.tableBand(sheet, all, at, "adding rows to the table in "+grid.FormatRef(sheet, all))
	if err != nil {
		return err
	}
	if last := e.used(sheet).R2; last+n > grid.MaxRows {
		return &Refused{fmt.Errorf("%s has no room for %d more rows", grid.QuoteSheet(sheet), n)}
	}
	if err := e.shiftBand(b, n); err != nil {
		return err
	}
	return e.lookRows(sheet, at-1, at, n, b.c1, b.c2)
}

// DeleteTableRows deletes data rows from..to of a table, in its own columns
// alone (see InsertTableRows).
func (e *Editor) DeleteTableRows(sheet string, all grid.Range, from, to int) error {
	b, own, err := e.tableBand(sheet, all, from, "deleting rows of the table in "+grid.FormatRef(sheet, all))
	if err != nil {
		return err
	}
	if own != nil {
		if err := own.keepsRows(from, to); err != nil {
			return &Refused{err}
		}
	}
	return e.shiftBand(b, from-to-1)
}
