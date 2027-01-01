package xlsx

import (
	"bytes"
	"iter"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Row and Column, not the upper left corner of the Anchor, say whose
// note this is. A box can lie over another note or have no Anchor at all.
func boxCell(sh []byte) (row, col int, ok bool) {
	r, c := shapeRow.FindSubmatch(sh), shapeColumn.FindSubmatch(sh)
	if r == nil || c == nil {
		return 0, 0, false
	}
	i, _ := strconv.Atoi(string(r[1]))
	j, _ := strconv.Atoi(string(c[1]))
	return i + 1, j + 1, i >= 0 && i < grid.MaxRows && j >= 0 && j < grid.MaxCols
}

// placeBox is shared by the two editors. Translate both edges by the
// same amount even at the edge of the sheet. Leave the offsets, size,
// visibility, colours, text formatting and producer's extensions alone.
func placeBox(sh []byte, row, col int) []byte {
	r, c, ok := boxCell(sh)
	if !ok || row == r && col == c {
		return sh
	}
	if r != row {
		sh = shapeRow.ReplaceAll(sh, []byte("<x:Row>"+strconv.Itoa(row-1)+"</x:Row>"))
	}
	if c != col {
		sh = shapeColumn.ReplaceAll(sh, []byte("<x:Column>"+strconv.Itoa(col-1)+"</x:Column>"))
	}
	return anchorEl.ReplaceAllFunc(sh, func(a []byte) []byte {
		parts := strings.Split(string(anchorEl.FindSubmatch(a)[1]), ",")
		if len(parts) != 8 {
			return a
		}
		for i, d := range []int{col - c, row - r} {
			if d == 0 {
				continue
			}
			j := 2 * i
			lo, e := strconv.Atoi(strings.TrimSpace(parts[j]))
			hi, f := strconv.Atoi(strings.TrimSpace(parts[j+4]))
			if e != nil || f != nil {
				return a
			}
			limit := grid.MaxCols
			if i == 1 {
				limit = grid.MaxRows
			}
			d = max(-lo, min(d, limit-1-hi))
			parts[j] = " " + strconv.Itoa(lo+d)
			parts[j+4] = " " + strconv.Itoa(hi+d)
		}
		return []byte("<x:Anchor>" + strings.TrimSpace(strings.Join(parts, ",")) + "</x:Anchor>")
	})
}

// A shape with a friendly name can have a second, numeric id (o:spid).
// Keep the ids of controls in particular: other parts refer to them.
var boxID = regexp.MustCompile(`\s(?:id|o:spid)\s*=\s*["']([^"']+)["']`)

type boxIDs struct {
	seen map[string]bool
	next int
}

func (ids *boxIDs) reserve(b []byte) {
	for _, m := range boxID.FindAllSubmatch(b, -1) {
		ids.seen[string(m[1])] = true
	}
}

// Range copies and newly made notes may reuse a number. Give just those
// shapes fresh ids, above every number already used by the drawing.
func (ids *boxIDs) assign(sh []byte) []byte {
	var out []byte
	last := 0
	for _, m := range boxID.FindAllSubmatchIndex(openTag.Find(sh), -1) {
		id := string(sh[m[2]:m[3]])
		if ids.seen[id] {
			id = "_x0000_s" + strconv.Itoa(ids.next)
			ids.next++
			out = append(out, sh[last:m[2]]...)
			out = append(out, id...)
			last = m[3]
		}
		ids.seen[id] = true
	}
	if last == 0 {
		return sh
	}
	return append(out, sh[last:]...)
}

// appendBoxes leaves the drawing's other shapes, shape types, controls,
// layout and namespaces intact. Excelize would write just one shape type.
func appendBoxes(b, boxes []byte) []byte {
	if len(boxes) == 0 {
		return b
	}
	if !bytes.Contains(b, []byte(`xmlns:x=`)) || !bytes.Contains(b, []byte(`xmlns:o=`)) || !bytes.Contains(b, []byte(`xmlns:v=`)) {
		b = declareVML(b)
	}
	if !hasNoteShapeType.Match(b) && bytes.Contains(boxes, []byte("#_x0000_t202")) {
		b = insertShapeType(b)
	}
	end := bytes.LastIndex(b, []byte("</xml>"))
	if end < 0 {
		return b
	}
	return slices.Concat(b[:end], boxes, b[end:])
}

var hasNoteShapeType = regexp.MustCompile(`<v:shapetype\b[^>]*\sid\s*=\s*["']_x0000_t202["']`)

// Excel repeats the same shape tags for thousands of notes. Scan directly
// to the closing tag in ordinary VML. Keep the regexp for unusual spelling
// or truncated elements. Both accept the open <br> in Excel's note text.
func shapeSpans(b []byte) iter.Seq2[int, int] {
	return func(yield func(int, int) bool) {
		const start = "<v:shape"
		const close = "</v:shape"
		for off := 0; off < len(b); {
			i := bytes.Index(b[off:], []byte(start))
			if i < 0 {
				return
			}
			i += off
			off = i + len(start)
			if off == len(b) {
				return
			}
			if b[off] == 't' {
				continue
			} // shapetype
			end := bytes.IndexByte(b[off:], '>')
			if end >= 0 && (b[off] == ' ' || b[off] == '>') {
				end += off
				if b[end-1] == '/' {
					if !yield(i, end+1) {
						return
					}
					off = end + 1
					continue
				}
				if j := bytes.Index(b[end+1:], []byte(close)); j >= 0 {
					j += end + 1 + len(close)
					if j < len(b) && b[j] == '>' {
						if !yield(i, j+1) {
							return
						}
						off = j + 1
						continue
					}
				}
			}
			for _, loc := range noteShape.FindAllIndex(b[i:], -1) {
				if !yield(i+loc[0], i+loc[1]) {
					return
				}
			}
			return
		}
	}
}

func replaceShapes(b []byte, change func([]byte) []byte) []byte {
	out := make([]byte, 0, len(b))
	prev := 0
	for start, end := range shapeSpans(b) {
		out = append(out, b[prev:start]...)
		out = append(out, change(b[start:end])...)
		prev = end
	}
	return append(out, b[prev:]...)
}
