package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"hash/maphash"
	"io"
	"regexp"
	"slices"
	"strconv"

	"github.com/eemax/sheets/internal/grid"
)

// CellLook is how a cell looks. Colours are #RRGGBB, "" for the automatic one
// (black text and lines, no fill).
type CellLook struct {
	Font         string
	Size         float64 // points
	Bold, Italic bool
	Strike       bool
	Underline    string // single, double, singleAccounting, doubleAccounting; "" for none
	Color        string
	// Fill is the colour behind the cell. Pattern is "" for a plain one;
	// where it names a pattern (lightUp, gray125, ...) or is "gradient", Fill
	// is the colour it comes to from afar.
	Fill, Pattern            string
	Top, Bottom, Left, Right Edge
	DiagonalUp, DiagonalDown Edge
	Align                    string // left, center, right, fill, justify, centerContinuous, distributed; "" by what the cell holds
	VAlign                   string // top, center, justify, distributed; "" for the bottom
	Wrap, Shrink             bool   // text goes on in more lines; or is made small enough to fit
	Indent                   int    // steps, of three spaces each
	Rotate                   int    // degrees, counter-clockwise: -90 to 90
	Stacked                  bool   // letters upright, one below the other
	NumberFormat             string // the code: General, 0.00, yyyy-mm-dd
	Unlocked                 bool   // can be typed into on a protected sheet
}

// Edge is a line along a cell: thin, medium, thick, double, hair, dashed,
// dotted, ...; no line where Style is "".
type Edge struct{ Style, Color string }

// sightLook is a cell format, with what a table's style under it asks.
type sightLook struct {
	CellLook
	inked, filled bool // has a font colour, a fill, that is not the workbook's own
}

type sightOn struct {
	Val string `xml:"val,attr"`
}

func (o *sightOn) on() bool { return o != nil && o.Val != "0" && o.Val != "false" }

type sightFont struct {
	B      *sightOn `xml:"b"`
	I      *sightOn `xml:"i"`
	Strike *sightOn `xml:"strike"`
	U      *sightOn `xml:"u"`
	Color  colorRef `xml:"color"`
	Size   sightOn  `xml:"sz"`
	Name   sightOn  `xml:"name"`
	Scheme sightOn  `xml:"scheme"`
}

type sightEdge struct {
	Style string   `xml:"style,attr"`
	Color colorRef `xml:"color"`
}

type sightStylesPart struct {
	NumFmts []struct {
		ID   int    `xml:"numFmtId,attr"`
		Code string `xml:"formatCode,attr"`
	} `xml:"numFmts>numFmt"`
	Fonts []sightFont `xml:"fonts>font"`
	Fills []struct {
		Pattern *struct {
			Type string    `xml:"patternType,attr"`
			Fg   *colorRef `xml:"fgColor"`
			Bg   *colorRef `xml:"bgColor"`
		} `xml:"patternFill"`
		Gradient *struct {
			Stops []struct {
				Color colorRef `xml:"color"`
			} `xml:"stop"`
		} `xml:"gradientFill"`
	} `xml:"fills>fill"`
	Borders []struct {
		Up       string    `xml:"diagonalUp,attr"`
		Down     string    `xml:"diagonalDown,attr"`
		Left     sightEdge `xml:"left"`
		Right    sightEdge `xml:"right"`
		Start    sightEdge `xml:"start"` // left and right, in strict files
		End      sightEdge `xml:"end"`
		Top      sightEdge `xml:"top"`
		Bottom   sightEdge `xml:"bottom"`
		Diagonal sightEdge `xml:"diagonal"`
	} `xml:"borders>border"`
	Named []struct {
		Font int `xml:"fontId,attr"`
	} `xml:"cellStyleXfs>xf"`
	Names []struct {
		Xf      int    `xml:"xfId,attr"`
		Builtin string `xml:"builtinId,attr"`
	} `xml:"cellStyles>cellStyle"`
	Xfs []struct {
		NumFmt int `xml:"numFmtId,attr"`
		Font   int `xml:"fontId,attr"`
		Fill   int `xml:"fillId,attr"`
		Border int `xml:"borderId,attr"`
		Align  struct {
			H      string `xml:"horizontal,attr"`
			V      string `xml:"vertical,attr"`
			Wrap   string `xml:"wrapText,attr"`
			Shrink string `xml:"shrinkToFit,attr"`
			Indent int    `xml:"indent,attr"`
			Rotate int    `xml:"textRotation,attr"`
		} `xml:"alignment"`
		Protection *struct {
			Locked string `xml:"locked,attr"`
		} `xml:"protection"`
	} `xml:"cellXfs>xf"`
}

// readLooks reads the cell formats of a workbook and its own font: the one of the
// Normal style, which column widths count in.
func (s *Sight) readLooks(p *pkg, part string) error {
	s.Font, s.Size = "Calibri", 11
	var x sightStylesPart
	if part != "" {
		if err := p.decode(part, &x); err != nil {
			return fmt.Errorf("reading styles: %w", err)
		}
	}
	pal := s.palette
	codes := map[int]string{0: "General"}
	for _, n := range x.NumFmts {
		codes[n.ID] = n.Code
	}
	type face struct {
		name string
		size float64
	}
	faceOf := func(i int) face {
		f := face{s.Font, s.Size}
		if i < 0 || i >= len(x.Fonts) {
			return f
		}
		if n := x.Fonts[i].Name.Val; n != "" {
			f.name = n
		}
		switch x.Fonts[i].Scheme.Val {
		case "minor":
			f.name = pal.minor.name(f.name)
		case "major":
			f.name = pal.major.name(f.name)
		}
		if v, err := strconv.ParseFloat(x.Fonts[i].Size.Val, 64); err == nil && v > 0 {
			f.size = v
		}
		return f
	}
	normal := 0
	for _, n := range x.Names {
		if n.Builtin == "0" && n.Xf >= 0 && n.Xf < len(x.Named) {
			normal = x.Named[n.Xf].Font
			break
		}
	}
	own := faceOf(normal)
	s.Font, s.Size = own.name, own.size
	var plain colorRef // the colour of text nobody gave one
	if len(x.Xfs) > 0 && x.Xfs[0].Font >= 0 && x.Xfs[0].Font < len(x.Fonts) {
		plain = x.Fonts[x.Xfs[0].Font].Color
	}
	edge := func(e sightEdge) Edge {
		if e.Style == "" || e.Style == "none" {
			return Edge{}
		}
		return Edge{e.Style, pal.color(e.Color)}
	}
	s.looks = make([]sightLook, len(x.Xfs))
	for i, xf := range x.Xfs {
		l := &s.looks[i]
		f := faceOf(xf.Font)
		l.Font, l.Size = f.name, f.size
		if xf.Font >= 0 && xf.Font < len(x.Fonts) {
			f := x.Fonts[xf.Font]
			l.Bold, l.Italic, l.Strike = f.B.on(), f.I.on(), f.Strike.on()
			if f.U != nil && f.U.Val != "none" {
				l.Underline = cmp.Or(f.U.Val, "single")
			}
			l.Color, l.inked = pal.color(f.Color), f.Color != plain
		}
		if xf.Fill >= 0 && xf.Fill < len(x.Fills) {
			switch f := x.Fills[xf.Fill]; {
			case f.Pattern != nil && f.Pattern.Type != "" && f.Pattern.Type != "none":
				l.filled = true
				var fg, bg string
				if f.Pattern.Fg != nil {
					fg = pal.color(*f.Pattern.Fg)
				}
				if f.Pattern.Bg != nil {
					bg = pal.color(*f.Pattern.Bg)
				}
				share, known := sightPatterns[f.Pattern.Type]
				if !known { // solid: all in the first, or in the only one given
					l.Fill = cmp.Or(fg, bg)
					break
				}
				l.Pattern = f.Pattern.Type
				l.Fill = sightMix(cmp.Or(fg, "#000000"), cmp.Or(bg, "#FFFFFF"), share)
			case f.Gradient != nil:
				l.filled, l.Pattern = true, "gradient"
				if n := len(f.Gradient.Stops); n > 0 {
					l.Fill = sightMix(cmp.Or(pal.color(f.Gradient.Stops[0].Color), "#FFFFFF"), cmp.Or(pal.color(f.Gradient.Stops[n-1].Color), "#FFFFFF"), .5)
				}
			}
		}
		if xf.Border >= 0 && xf.Border < len(x.Borders) {
			b := x.Borders[xf.Border]
			l.Top, l.Bottom = edge(b.Top), edge(b.Bottom)
			l.Left, l.Right = cmp.Or(edge(b.Left), edge(b.Start)), cmp.Or(edge(b.Right), edge(b.End))
			if truthy(b.Up) {
				l.DiagonalUp = edge(b.Diagonal)
			}
			if truthy(b.Down) {
				l.DiagonalDown = edge(b.Diagonal)
			}
		}
		a := xf.Align
		if a.H != "general" {
			l.Align = a.H
		}
		if a.V != "bottom" {
			l.VAlign = a.V
		}
		l.Wrap, l.Shrink, l.Indent = truthy(a.Wrap), truthy(a.Shrink), a.Indent
		switch {
		case a.Rotate == 255:
			l.Stacked = true
		case a.Rotate > 90: // 91 to 180: clockwise
			l.Rotate = 90 - a.Rotate
		default:
			l.Rotate = a.Rotate
		}
		l.Unlocked = xf.Protection != nil && (xf.Protection.Locked == "0" || xf.Protection.Locked == "false")
		code, ok := codes[xf.NumFmt]
		if !ok {
			code, _ = grid.BuiltinFormatCode(xf.NumFmt)
		}
		l.NumberFormat = cmp.Or(code, "General")
	}
	if len(s.looks) == 0 {
		s.looks = []sightLook{{CellLook: CellLook{Font: s.Font, Size: s.Size, NumberFormat: "General"}}}
	}
	return nil
}

// Styles are the cell formats of a sheet's cells, by number (Sight.Look says
// what a number is). They never change.
type Styles struct {
	rows  []sightRow
	kinds [][]sightRun // runs of cells, each once: most rows look like others
	cols  []ColSize
}

// sightRow is a row of the file: its cells are kinds[kind].
type sightRow struct {
	row   int32
	kind  uint32
	style int32 // the row's own, for the cells it does not have; -1 for none
}

// sightRun is a run of cells in one format.
type sightRun struct {
	from, to uint16
	style    uint32 // times two, and one more where the cells are empty
}

func (st *Styles) row(row int) *sightRow {
	i := row - 1 // where it is in a sheet without gaps
	if i < 0 || i >= len(st.rows) || int(st.rows[i].row) != row {
		var ok bool
		if i, ok = slices.BinarySearchFunc(st.rows, row, func(r sightRow, n int) int { return int(r.row) - n }); !ok {
			return nil
		}
	}
	return &st.rows[i]
}

// At is the format of a cell. One the file does not have takes its row's, and
// where the row has none its column's.
func (st *Styles) At(row, col int) int {
	if st == nil {
		return 0
	}
	if r := st.row(row); r != nil {
		runs := st.kinds[r.kind]
		i, ok := slices.BinarySearchFunc(runs, col, func(x sightRun, n int) int {
			switch {
			case int(x.to) < n:
				return -1
			case int(x.from) > n:
				return 1
			}
			return 0
		})
		if ok {
			return int(runs[i].style >> 1)
		}
		if r.style >= 0 {
			return int(r.style)
		}
	}
	i, ok := slices.BinarySearchFunc(st.cols, col, func(c ColSize, n int) int {
		switch {
		case c.To < n:
			return -1
		case c.From > n:
			return 1
		}
		return 0
	})
	if ok {
		return st.cols[i].Style
	}
	return 0
}

// Each calls fn for the cells the file has within r, run by run: cells from
// to to of a row in one format, all of them empty (nothing but a look) or none.
func (st *Styles) Each(r grid.Range, fn func(row, from, to, style int, empty bool)) {
	if st == nil {
		return
	}
	i, _ := slices.BinarySearchFunc(st.rows, r.R1, func(x sightRow, n int) int { return int(x.row) - n })
	for ; i < len(st.rows) && int(st.rows[i].row) <= r.R2; i++ {
		for _, x := range st.kinds[st.rows[i].kind] {
			if from, to := max(int(x.from), r.C1), min(int(x.to), r.C2); from <= to {
				fn(int(st.rows[i].row), from, to, int(x.style>>1), x.style&1 == 1)
			}
		}
	}
}

// Used is the box around the cells the file has, empty ones too: how far a
// sheet's looks reach. It has no rows where the file has no cells.
func (st *Styles) Used() grid.Range {
	out := grid.Range{R1: 1, C1: 1}
	if st == nil {
		return out
	}
	for _, r := range st.rows {
		if runs := st.kinds[r.kind]; len(runs) > 0 {
			out = out.Union(grid.Range{R1: int(r.row), C1: int(runs[0].from), R2: int(r.row), C2: int(runs[len(runs)-1].to)})
		}
	}
	return out
}

// sightCells reads the rows of a sheet part: their sizes, and the format of
// each cell.
type sightCells struct {
	Styles
	sizes   []RowSize
	outline grid.Outline
	every   bool // sizes has every row: the rest are hidden
	// Of a piece of a part: it begins among the rows, after row, and is cut
	// before one, to go on in the next.
	within, cut bool
	row         int

	runs  []sightRun
	seen  map[uint64]uint32
	seed  maphash.Seed
	bytes []byte
}

// put ends a row.
func (s *sightCells) put(row, style int, sorted bool) {
	if !sorted {
		slices.SortStableFunc(s.runs, func(a, b sightRun) int { return int(a.from) - int(b.from) })
	}
	add := func(kind int) {
		s.rows = append(s.rows, sightRow{int32(row), uint32(kind), int32(style)})
		s.runs = s.runs[:0]
	}
	if n := len(s.rows); n > 0 && slices.Equal(s.runs, s.kinds[s.rows[n-1].kind]) {
		add(int(s.rows[n-1].kind))
		return
	}
	s.bytes = s.bytes[:0]
	for _, r := range s.runs {
		s.bytes = append(s.bytes, byte(r.from), byte(r.from>>8), byte(r.to), byte(r.to>>8), byte(r.style), byte(r.style>>8), byte(r.style>>16), byte(r.style>>24))
	}
	sum := maphash.Bytes(s.seed, s.bytes)
	if k, ok := s.seen[sum]; ok && slices.Equal(s.runs, s.kinds[k]) {
		add(int(k))
		return
	}
	s.seen[sum] = uint32(len(s.kinds))
	s.kinds = append(s.kinds, slices.Clone(s.runs))
	add(len(s.kinds) - 1)
}

// read goes through a sheet part once, by its tags alone, and gives what
// stands before its cells and after them. (encoding/xml takes twenty times as
// long, which on a large sheet is a second.) Elements count by their name
// without a prefix, and values may stand in either quotes.
func (s *sightCells) read(b []byte) (head, tail []byte, err error) {
	s.seed, s.seen = maphash.MakeSeed(), map[uint64]uint32{}
	broken := func() ([]byte, []byte, error) {
		return nil, nil, fmt.Errorf("its XML breaks off: %w", io.ErrUnexpectedEOF)
	}
	var (
		in            = s.within
		inRow, sorted bool
		row, style    = s.row, 0 // of the row being read
		col           int
		open          bool // a cell is being read:
		cell          uint32
		empty         bool
	)
	endCell := func() {
		if !open {
			return
		}
		open = false
		v := cell << 1
		if empty {
			v |= 1
		}
		if n := len(s.runs); n > 0 && int(s.runs[n-1].to) == col-1 && s.runs[n-1].style == v {
			s.runs[n-1].to = uint16(col)
			return
		} else if n > 0 && int(s.runs[n-1].to) >= col {
			sorted = false
		}
		s.runs = append(s.runs, sightRun{uint16(col), uint16(col), v})
	}
	endRow := func() {
		endCell()
		if inRow {
			s.put(row, style, sorted)
		}
		inRow = false
	}
	for i := 0; ; {
		k := bytes.IndexByte(b[i:], '<')
		if k < 0 {
			break
		}
		lt := i + k
		i = lt + 1
		if i >= len(b) {
			return broken()
		}
		switch b[i] {
		case '!', '?':
			end := ">"
			switch {
			case bytes.HasPrefix(b[i:], []byte("!--")):
				i, end = i+3, "-->"
			case bytes.HasPrefix(b[i:], []byte("![CDATA[")):
				end = "]]>"
			case b[i] == '?':
				end = "?>"
			}
			k := bytes.Index(b[i:], []byte(end))
			if k < 0 {
				return broken()
			}
			i += k + len(end)
			continue
		case '/':
			name, at := sightName(b, i+1)
			i = at
			switch string(name) {
			case "row":
				endRow()
			case "sheetData":
				endRow()
				k := bytes.IndexByte(b[i:], '>')
				if k < 0 {
					return broken()
				}
				s.sort()
				return head, b[i+k+1:], nil
			}
			continue
		}
		name, at := sightName(b, i)
		i = at
		if !in {
			switch string(name) {
			case "sheetFormatPr": // a sheet whose rows are hidden unless it says otherwise
				for more := true; more; {
					var name, v []byte
					if name, v, i, more, _ = sightAttr(b, i); string(name) == "zeroHeight" && truthy(string(v)) || string(name) == "defaultRowHeight" && noHeight(string(v)) {
						s.every = true
					}
				}
			case "sheetData":
				in, head = true, b[:lt]
				closed, at := false, i
				for more := true; more; {
					_, _, at, more, closed = sightAttr(b, at)
				}
				if i = at; closed {
					return head, b[i:], nil
				}
			}
			continue
		}
		switch string(name) {
		case "c":
			endCell()
			col++
			cell, empty, open = 0, true, true
			for {
				name, v, at, more, _ := sightAttr(b, i)
				i = at
				if !more {
					break
				}
				if len(name) != 1 {
					continue
				}
				switch name[0] {
				case 'r':
					n := 0
					for _, c := range v {
						if c |= 0x20; c < 'a' || c > 'z' || n > grid.MaxCols {
							break
						}
						n = n*26 + int(c-'a'+1)
					}
					if n > 0 {
						col = n
					}
				case 's':
					cell = uint32(sightInt(v))
				}
			}
			if col > grid.MaxCols {
				open = false
			}
		case "f", "is":
			empty = false
		case "v":
			k := bytes.IndexByte(b[i:], '>')
			if k < 0 || i+k+1 >= len(b) {
				return broken()
			}
			if b[i+k-1] != '/' && (b[i+k+1] != '<' || bytes.HasPrefix(b[i+k+1:], []byte("<!"))) {
				empty = false
			}
			i += k + 1
		case "row":
			endRow()
			row++
			style, col, sorted, inRow = -1, 0, true, true
			var size RowSize
			own, format, custom := 0, false, false
			level, folded := 0, false
			for {
				name, v, at, more, _ := sightAttr(b, i)
				i = at
				if !more {
					break
				}
				switch string(name) {
				case "r":
					if n := sightInt(v); n > 0 {
						row = n
					}
				case "s":
					own = sightInt(v)
				case "customFormat":
					format = truthy(string(v))
				case "ht":
					h, err := strconv.ParseFloat(string(v), 64)
					size.Height = h
					size.Hidden = size.Hidden || err == nil && h == 0
				case "customHeight":
					custom = truthy(string(v))
				case "hidden":
					size.Hidden = size.Hidden || truthy(string(v))
				case "outlineLevel":
					level = sightInt(v)
				case "collapsed":
					folded = truthy(string(v))
				}
			}
			if row > grid.MaxRows {
				return nil, nil, fmt.Errorf("it has a row %d, past the last there is", row)
			}
			if format { // without it Excel does not look at s
				style = own
			}
			size.From, size.To, size.Style, size.Fitted = row, row, style, size.Height > 0 && !custom
			if s.every || size.Height > 0 || size.Hidden || style >= 0 {
				s.sizes = append(s.sizes, size)
			}
			s.outline.Rows = grid.AddLevel(s.outline.Rows, row, row, level)
			if folded {
				s.outline.FoldedRows = append(s.outline.FoldedRows, row)
			}
		}
	}
	if in && !s.cut {
		return broken()
	}
	if in {
		endRow()
		return head, nil, nil
	}
	return b, nil, nil
}

// take adds the rows of the piece that follows.
func (s *sightCells) take(o *sightCells) {
	s.every = s.every || o.every
	to := make([]uint32, len(o.kinds))
	for i, k := range o.kinds {
		// Pieces are alike: what a kind is was mostly met among the first.
		at := slices.IndexFunc(s.kinds[:min(len(s.kinds), 256)], func(x []sightRun) bool { return slices.Equal(x, k) })
		if at < 0 {
			at = len(s.kinds)
			s.kinds = append(s.kinds, k)
		}
		to[i] = uint32(at)
	}
	for _, r := range o.rows {
		r.kind = to[r.kind]
		s.rows = append(s.rows, r)
	}
	s.sizes = append(s.sizes, o.sizes...)
	for _, l := range o.outline.Rows {
		s.outline.Rows = grid.AddLevel(s.outline.Rows, l.From, l.To, l.Level)
	}
	s.outline.FoldedRows = append(s.outline.FoldedRows, o.outline.FoldedRows...)
}

// rowsTag begins the element of a sheet's rows; its bare name may be a code name too.
var rowsTag = regexp.MustCompile(`<(?:[\w.-]+:)?sheetData[\s/>]`)

// restHidden tells whether a sheet's part, of which b is the beginning, says that rows
// it does not list are hidden.
func restHidden(b []byte) bool {
	at := rowsTag.FindIndex(b)
	if at == nil {
		return false
	}
	s := sightCells{cut: true}
	_, _, _ = s.read(b[:at[0]])
	return s.every
}

// sort puts the rows in order, should the file not have them so, and those
// next to each other of one size together.
func (s *sightCells) sort() {
	if byRow := func(a, b sightRow) int { return int(a.row) - int(b.row) }; !slices.IsSortedFunc(s.rows, byRow) {
		slices.SortStableFunc(s.rows, byRow)
		slices.SortStableFunc(s.sizes, func(a, b RowSize) int { return a.From - b.From })
	}
	kept := s.sizes[:0]
	for _, z := range s.sizes {
		if n := len(kept); n > 0 && kept[n-1].To == z.From-1 {
			if last := kept[n-1]; last.Height == z.Height && last.Fitted == z.Fitted && last.Hidden == z.Hidden && last.Style == z.Style {
				kept[n-1].To = z.To
				continue
			}
		}
		kept = append(kept, z)
	}
	s.sizes = slices.Clip(slices.Clone(kept))
}

// sightName reads an element's name at i, without its prefix.
func sightName(b []byte, i int) (name []byte, next int) {
	from := i
	for ; i < len(b); i++ {
		switch b[i] {
		case ':':
			from = i + 1
		case ' ', '>', '/', '\t', '\n', '\r':
			return b[from:i], i
		}
	}
	return b[from:], i
}

// sightAttr reads the next attribute of a tag from i on. more is false at the
// tag's end, with next after it, and closed where the tag closes itself.
func sightAttr(b []byte, i int) (name, value []byte, next int, more, closed bool) {
	space := func() {
		for i < len(b) && (b[i] == ' ' || b[i] == '\n' || b[i] == '\r' || b[i] == '\t') {
			i++
		}
	}
	space()
	if i >= len(b) {
		return nil, nil, i, false, false
	}
	if b[i] == '>' {
		return nil, nil, i + 1, false, false
	}
	if b[i] == '/' {
		return nil, nil, min(i+2, len(b)), false, true
	}
	from := i
	for i < len(b) && b[i] != '=' && b[i] != ' ' && b[i] != '\n' && b[i] != '\r' && b[i] != '\t' && b[i] != '>' {
		i++
	}
	name = b[from:i]
	space()
	if i >= len(b) || b[i] != '=' {
		return nil, nil, i, false, false
	}
	i++
	space()
	if i >= len(b) || b[i] != '"' && b[i] != '\'' {
		return nil, nil, i, false, false
	}
	k := bytes.IndexByte(b[i+1:], b[i])
	if k < 0 {
		return nil, nil, len(b), false, false
	}
	return name, b[i+1 : i+1+k], i + k + 2, true, false
}

// sightInt reads a whole number, 0 for what is none.
func sightInt(v []byte) int {
	n := 0
	for _, c := range bytes.TrimSpace(v) {
		if c < '0' || c > '9' || n > 1<<27 {
			return 0
		}
		n = n*10 + int(c-'0')
	}
	return n
}
