package xlsx

import (
	"bytes"
	"fmt"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A sheet's objects follow different things from references to that sheet.
// A sort carries a row's objects, not references to the row; a paste carries
// copies, a cut the originals. Clear All takes sparklines but not floating
// objects. The full editor applies the drawing part immediately (another
// command might add to it); the sheet itself and VML wait until save.
type objectEdit struct {
	src                 grid.Range
	rows                []int        // permutation, indexed from src.R1
	dst                 []grid.Range // one for a cut, possibly many for a copy
	copy, clear, across bool
}

func (o *objectEdit) step() followStep {
	unchanged := func(f string) string { return f }
	return followStep{refs: unchanged, cells: unchanged, objects: o}
}

func (w *follower) objectsOnly() bool {
	for _, s := range w.steps {
		if s.objects == nil {
			return false
		}
	}
	return true
}

// inOrder applies the usual line and reference rewrites together between
// object edits. A second sort in a script sees the first sort's result.
func (w *follower) inOrder(usual func(*follower), objects func(*objectEdit)) {
	home, start := w.home, 0
	flush := func(end int) {
		if start < end {
			part := &follower{home: home, steps: w.steps[start:end]}
			usual(part)
			home = part.now()
		}
	}
	for i, s := range w.steps {
		if s.objects != nil {
			flush(i)
			objects(s.objects)
			start = i + 1
		}
	}
	flush(len(w.steps))
}

// anchorPosition: from, to; row, column; zero-based number, offset. An
// endpoint on a grid line belongs to the preceding cell. A true one-cell
// anchor has no second cell: its origin alone tells where it goes.
type anchorPosition [2][2][2]int

func (a anchorPosition) cells() grid.Range {
	last := func(dir int) int {
		n := a[1][dir][0] + 1
		if a[1][dir][1] == 0 {
			n--
		}
		return max(n, a[0][dir][0]+1)
	}
	return grid.Range{R1: a[0][0][0] + 1, C1: a[0][1][0] + 1, R2: last(0), C2: last(1)}
}

func (a anchorPosition) shifted(dr, dc int) anchorPosition {
	for i := range a {
		a[i][0][0] += dr
		a[i][1][0] += dc
	}
	return a
}

// Movement is all or nothing. In particular a picture spanning sorted
// rows must not be turned upside down by moving its corners separately.
func (o *objectEdit) carries(r grid.Range) bool {
	return !o.clear && !o.across && o.src.Intersect(r) == r && (o.rows == nil || r.R1 == r.R2)
}

func (o *objectEdit) delta(row int) (int, int) {
	if o.rows != nil {
		i := row - o.src.R1
		return o.rows[i] - i, 0
	}
	return o.dst[0].R1 - o.src.R1, o.dst[0].C1 - o.src.C1
}

func (w *follower) position(at anchorPosition, mode anchorMode) (anchorPosition, bool) {
	if mode == anchorFixed {
		return at, true
	}
	stays := true
	w.inOrder(func(part *follower) {
		for dir := range 2 {
			f, t, ok := part.sides(at[0][dir], at[1][dir], dir == 1, mode)
			at[0][dir], at[1][dir] = f, t
			stays = stays && ok
		}
	}, func(o *objectEdit) {
		r := at.cells()
		if !o.copy && o.carries(r) {
			at = at.shifted(o.delta(r.R1))
		}
	})
	return at, stays
}

var (
	sheetControl  = element("(?:control|oleObject)")
	emptyControls = regexp.MustCompile(`(?s)<(?:controls|oleObjects)\b[^>]*>\s*</(?:controls|oleObjects)>`)
)

// A form control can have all three anchors: worksheet, DrawingML, VML.
// Take out the control itself too when its whole footprint is deleted.
func (w *follower) controlAnchors(t []byte) []byte {
	if !bytes.Contains(t, []byte("anchor")) {
		return t
	}
	gone := false
	move := func(a []byte) ([]byte, bool) {
		open := openTag.Find(a)
		on := func(name string) bool { v, _ := tagAttr(open, name); return v == "1" || v == "true" }
		mode := anchorFixed
		if on("moveWithCells") {
			mode = anchorMoves
			if on("sizeWithCells") {
				mode = anchorSizes
			}
		}
		return w.anchor(a, mode)
	}
	t = sheetControl.ReplaceAllFunc(t, func(el []byte) []byte {
		if a := cellsAnchor.Find(el); a != nil {
			now, ok := move(a)
			if !ok {
				gone = true
				return nil
			}
			return bytes.Replace(el, a, now, 1)
		}
		return el
	})
	if gone {
		t = alternate.ReplaceAll(t, nil)
		t = emptyControls.ReplaceAll(t, nil)
		t = alternate.ReplaceAll(t, nil)
	}
	return t
}

var (
	shapeIdentity = regexp.MustCompile(`<(?:[\w.-]+:)?cNvPr\b[^>]*>`)
	simpleDrawing = regexp.MustCompile(`<(?:[\w.-]+:)?(?:pic|sp)\b`)
	linkedDrawing = regexp.MustCompile(`(?:compatExt|spid=|cameraTool|AlternateContent|\bmacro="[^"]+|\btextlink="[^"]+)`)
	// Excel puts a creation ID on ordinary pictures and shapes too. It
	// belongs to the original. Remove only an extension holding it alone.
	creationExt     = regexp.MustCompile(`<(?:[\w.-]+:)?ext\b[^>]*>\s*<(?:[\w.-]+:)?creationId\b[^>]*(?:/>|>\s*</(?:[\w.-]+:)?creationId>)\s*</(?:[\w.-]+:)?ext>`)
	creationTag     = regexp.MustCompile(`<(?:[\w.-]+:)?creationId\b`)
	emptyDrawingExt = regexp.MustCompile(`<(?:[\w.-]+:)?extLst\b[^>]*>\s*</(?:[\w.-]+:)?extLst>`)
)

// A plain picture or shape on the same sheet can reuse its media and
// relationships, but needs its own shape identity. Never duplicate a
// control's visual half without the control or a chart without its part.
func copyDrawings(b []byte, o *objectEdit, report, fixed *objectReport) []byte {
	used := map[string]bool{}
	next := 1
	for _, tag := range shapeIdentity.FindAll(b, -1) {
		id, _ := tagAttr(tag, "id")
		name, _ := tagAttr(tag, "name")
		used[id], used[strings.ToLower(name)] = true, true
	}
	return drawnAnchor.ReplaceAllFunc(b, func(el []byte) []byte {
		at, mode := drawingPlace(el)
		r := at.cells()
		if !o.src.Contains(r.R1, r.C1) {
			return el
		}
		if mode == anchorFixed {
			fixed.left(r)
			return el
		}
		tags := shapeIdentity.FindAll(el, 2)
		if !o.carries(r) || len(tags) != 1 || !simpleDrawing.Match(el) || linkedDrawing.Match(el) {
			report.left(r)
			return el
		}
		template := el
		if bytes.Contains(el, []byte("creationId")) {
			template = emptyDrawingExt.ReplaceAll(creationExt.ReplaceAll(el, nil), nil)
			if creationTag.Match(template) { // not safe to duplicate an ID in an unfamiliar extension
				report.left(r)
				return el
			}
		}
		id, ok := attrOf(tags[0], "id")
		name, named := attrOf(tags[0], "name")
		if !ok || !named || id == "" {
			report.left(r)
			return el
		}
		out := bytes.Clone(el)
		for _, d := range o.dst {
			if d == o.src {
				continue
			}
			var num, title string
			for {
				num = strconv.Itoa(next)
				next++
				title = name + " " + num
				if !used[num] && !used[strings.ToLower(title)] {
					break
				}
			}
			used[num], used[strings.ToLower(title)] = true, true
			now := setAttrOf(setAttrOf(tags[0], "id", num), "name", title)
			clone := bytes.Replace(template, tags[0], now, 1)
			out = append(out, writeAnchor(clone, at.shifted(d.R1-o.src.R1, d.C1-o.src.C1))...)
		}
		return out
	})
}

type objectReport struct {
	places []grid.Range
	count  int
}

func (p *objectReport) left(r grid.Range) {
	if p.count < 6 { // firstPlaces shows five, and whether there were more
		p.places = append(p.places, r)
	}
	p.count++
}

func (p *objectReport) leftCell(row, col int) {
	p.left(grid.Range{R1: row, C1: col, R2: row, C2: col})
}

func (p objectReport) where(sheet string) string {
	var at []string
	for _, r := range p.places {
		at = append(at, grid.FormatRef(sheet, r))
	}
	return firstPlaces(at)
}

func (p objectReport) say(sheet, kind, why string, warnings *[]string) {
	if p.count == 0 {
		return
	}
	*warnings = append(*warnings, fmt.Sprintf("%s at %s stayed in place (%d left): %s; check it in Excel", plural(p.count, kind), p.where(sheet), p.count, why))
}

func (o *objectEdit) leftWhy() string {
	why := "it crosses the edge of the range"
	if o.rows != nil {
		why = "it spans more than one sorted row or crosses the edge of the range"
	} else if o.across {
		why = "sheets does not transfer floating drawings between sheets"
	} else if o.copy {
		why = "sheets copies only whole, plain pictures and shapes on the same sheet, not charts, linked objects or controls"
	}
	return why
}

func (w *follower) drawObjects(b []byte, o *objectEdit, warnings *[]string) []byte {
	var p, fixed objectReport
	b = plainTags(b)
	if o.copy {
		b = copyDrawings(b, o, &p, &fixed)
	} else {
		b = drawnAnchor.ReplaceAllFunc(b, func(el []byte) []byte {
			at, mode := drawingPlace(el)
			r := at.cells()
			// A sort goes by the markers, even when editAs would hold
			// the drawing still on a line insertion. A true absolute
			// anchor has no markers and is never visited here. Excel
			// leaves an end marker on the next row even at offset zero.
			if !o.src.Contains(r.R1, r.C1) {
				return el
			}
			if mode == anchorFixed && o.rows == nil {
				fixed.left(r)
				return el
			}
			if !o.carries(r) || o.rows != nil && at[1][0][0] > at[0][0][0] {
				p.left(r)
				return el
			}
			return writeAnchor(el, at.shifted(o.delta(r.R1)))
		})
	}
	p.say(w.home, "drawing", o.leftWhy(), warnings)
	fixed.say(w.home, "fixed drawing", "set not to move or size with cells", warnings)
	return b
}

func (e *Editor) changeObjects(sheet string, o objectEdit) error {
	w := e.patches.follow[sheet]
	if w == nil {
		return nil
	}
	if !o.clear {
		if err := e.moveDrawn(sheet, o.step()); err != nil {
			return err
		}
		if o.copy || o.across {
			e.checkOldDrawing(sheet, w, o)
		}
	}
	if o.across {
		// A cut is reported by leftBehind. A copy has no line operation
		// for that report to see.
		if o.copy {
			if p, parts, err := e.patches.openedPkg(); err == nil {
				if b, err := p.readSized(parts[w.home]); err == nil {
					_, tail := outsideCells(b)
					var sparks objectReport
					for _, m := range sparkOne.FindAll(w.tail(usualPrefixes(startOf(b), tail)), -1) {
						if r, ok := sparkCell(m); ok && o.src.Contains(r.R1, r.C1) {
							sparks.left(r)
						}
					}
					if sparks.count > 0 {
						e.warnings = append(e.warnings, plural(sparks.count, "sparkline")+" at "+sparks.where(sheet)+" not copied between sheets; copy in Excel")
					}
				}
			}
		}
		return nil
	}
	w.add(o.step())
	return nil
}

// Some producers keep a form control in VML alone. There is no DrawingML
// shape to say what cannot be copied. Read the anchor as it now stands,
// since earlier commands in the same script can have shifted it.
func (e *Editor) checkOldDrawing(sheet string, w *follower, o objectEdit) {
	var controls, buttons objectReport
	for _, r := range e.partRels(e.parts[sheet]) {
		if !strings.HasSuffix(r.Type, "/vmlDrawing") {
			continue
		}
		if raw, ok := e.f.beside().Pkg.Load(r.Target); ok {
			vml := w.controls(raw.([]byte))
			for i, j := range shapeSpans(vml) {
				sh := vml[i:j]
				if noteType.Match(sh) {
					continue
				}
				m := anchorEl.FindSubmatch(sh)
				if m == nil {
					continue
				}
				pos := strings.Split(string(m[1]), ",")
				if len(pos) != 8 {
					continue
				}
				col, a := strconv.Atoi(strings.TrimSpace(pos[0]))
				row, b := strconv.Atoi(strings.TrimSpace(pos[2]))
				if a == nil && b == nil && o.src.Contains(row+1, col+1) {
					if typ := vmlObject.FindSubmatch(sh); typ != nil && strings.EqualFold(string(typ[1]), "Button") {
						buttons.leftCell(row+1, col+1)
					} else {
						controls.leftCell(row+1, col+1)
					}
				}
			}
		}
	}
	const why = "sheets does not copy form controls or move them between sheets"
	controls.say(sheet, "form control", why, &e.warnings)
	buttons.say(sheet, "button", why, &e.warnings)
}

func sparkCell(el []byte) (grid.Range, bool) {
	if m := xmSqrefEl.FindSubmatch(el); m != nil {
		r, err := grid.ParseRange(strings.ReplaceAll(strings.TrimSpace(string(m[2])), "$", ""))
		return r, err == nil
	}
	return grid.Range{}, false
}

// A sparkline's relative data range travels with it on sort or copy.
// Keep group settings and the date axis shared; absolute references stay.
func (w *follower) sparkEdits(group []byte) []byte {
	w.inOrder(func(part *follower) {
		if len(group) > 0 {
			group = part.sparklines(group)
		}
	}, func(o *objectEdit) {
		if !o.clear && !o.copy && o.rows == nil {
			return // a cut uses its reference step
		}
		group = sparkOne.ReplaceAllFunc(group, func(el []byte) []byte {
			r, ok := sparkCell(el)
			if !ok {
				return el
			}
			there := func(dr, dc int) []byte {
				now := shifted(r, dr, dc)
				x := xmSqrefEl.ReplaceAll(el, []byte("${1}"+now.String()+"${3}"))
				return xmFEl.ReplaceAllFunc(x, func(f []byte) []byte {
					return rewriteGroup(xmFEl, f, func(s string) string { return formula.Shift(s, dr, dc) })
				})
			}
			inside := o.src.Contains(r.R1, r.C1)
			switch {
			case o.clear && inside:
				return nil
			case o.copy:
				var out []byte
				if !o.dst[0].Union(o.dst[len(o.dst)-1]).Contains(r.R1, r.C1) {
					out = bytes.Clone(el)
				}
				if inside {
					for _, d := range o.dst {
						out = append(out, there(d.R1-o.src.R1, d.C1-o.src.C1)...)
					}
				}
				return out
			case o.rows != nil && inside:
				return there(o.delta(r.R1))
			}
			return el
		})
		if !sparkOne.Match(group) {
			group = nil
		}
	})
	return group
}
