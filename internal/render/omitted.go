package render

import (
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Name a few of each kind, so a sheet of thumbnails does not hide the
// one picture laid over them (or the other way round).
func examples(n int, label func(int) string) string {
	var names []string
	for i := range min(n, 4) {
		names = append(names, label(i))
	}
	if n > len(names) {
		names = append(names, fmt.Sprintf("%d more", n-len(names)))
	}
	return strings.Join(names, ", ")
}

func object(kind, name, where string) string {
	if name != "" {
		kind += " " + strconv.Quote(grid.Truncate(name, 48))
	}
	if where != "" {
		kind += " at " + where
	}
	return kind
}

func (sh *sheet) notePictures(pictures xlsx.SheetPictures) {
	if pictures.Background {
		sh.missing = append(sh.missing, "sheet background picture")
	}
	if n := len(pictures.InCells); n > 0 {
		sh.missing = append(sh.missing, examples(n, func(i int) string { return "picture in " + pictures.InCells[i] }))
	}
	if n := len(pictures.OverCells); n > 0 {
		sh.missing = append(sh.missing, examples(n, func(i int) string {
			p := pictures.OverCells[i]
			return object("picture", p.What, p.Where)
		}))
	}
}

func (sh *sheet) noteDrawings(view grid.Range, sparks bool, locations []grid.Range, shapes []xlsx.Drawn) {
	if sparks {
		msg := "sparklines"
		locations = slices.DeleteFunc(locations, func(r grid.Range) bool { return view.Intersect(r).Empty() })
		if len(locations) > 0 {
			msg += " in " + examples(len(locations), func(i int) string { return locations[i].String() })
		}
		sh.missing = append(sh.missing, msg)
	}
	// A shape may reach in from outside the requested range. Only
	// exclude it when the anchor tells us it cannot.
	groups := map[string][]xlsx.Drawn{}
	var kinds []string
	for _, s := range shapes {
		if s.Row > view.R2 || s.Col > view.C2 ||
			s.ToRow > 0 && s.ToRow < view.R1 || s.ToCol > 0 && s.ToCol < view.C1 {
			continue
		}
		if groups[s.Kind] == nil {
			kinds = append(kinds, s.Kind)
		}
		groups[s.Kind] = append(groups[s.Kind], s)
	}
	for _, kind := range kinds {
		group := groups[kind]
		sh.missing = append(sh.missing, examples(len(group), func(i int) string {
			s := group[i]
			where := ""
			if s.Row > 0 && s.Col > 0 {
				where = grid.CellName(s.Row, s.Col)
			}
			return object(s.Kind, s.Name, where)
		}))
	}
}

var colourCode = regexp.MustCompile(`(?i)^\[(black|blue|cyan|green|magenta|red|white|yellow|color *([1-9]|[1-4][0-9]|5[0-6]))\]$`)

// formatColour skips quoted text, escaped characters and other bracket
// codes such as [h] and [>100].
func formatColour(code string) string {
	for i := 0; i < len(code); i++ {
		switch code[i] {
		case '"':
			next := strings.IndexByte(code[i+1:], '"')
			if next < 0 {
				return ""
			}
			i += next + 1
		case '\\', '_', '*':
			i++
		case '[':
			end := strings.IndexByte(code[i:], ']')
			if end < 0 {
				return ""
			}
			if token := code[i : i+end+1]; colourCode.MatchString(token) {
				return token
			}
			i += end
		}
	}
	return ""
}
