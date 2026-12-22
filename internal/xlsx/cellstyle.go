package xlsx

import (
	"strings"

	"github.com/xuri/excelize/v2"
)

// CellStyle is cell format id of a workbook, its colours as six digits: what
// NewStyle takes, so that a format read, changed and written keeps them.
//
// Every format is read here, never with excelize's GetStyle. That one takes
// the first two digits off a colour only when they are FF, and NewStyle puts FF
// before whatever it is given: a colour as openpyxl writes it (00FFFF00) comes
// back as FF00FFFF00, which Excel and openpyxl do not read. It loses the
// colour of red without them (FF0000), mixes up one with a tint, gives none in
// a workbook without a theme, and "" for a line without a colour of its own.
func CellStyle(f *excelize.File, id int) (*excelize.Style, error) {
	s, err := f.GetStyle(id)
	if err != nil {
		return nil, err
	}
	if ss := f.Styles; ss != nil && ss.CellXfs != nil && id >= 0 && id < len(ss.CellXfs.Xf) {
		xf := ss.CellXfs.Xf[id]
		if s.Font != nil && ss.Fonts != nil && xf.FontID != nil && *xf.FontID >= 0 && *xf.FontID < len(ss.Fonts.Font) {
			if c := ss.Fonts.Font[*xf.FontID].Color; c != nil && c.RGB != "" {
				s.Font.Color = c.RGB // its tint is the font's own
			}
		}
		if s.Fill.Type == "pattern" && ss.Fills != nil && xf.FillID != nil && *xf.FillID >= 0 && *xf.FillID < len(ss.Fills.Fill) {
			if p := ss.Fills.Fill[*xf.FillID].PatternFill; p != nil {
				c := p.FgColor
				if c == nil || c.Auto {
					c = p.BgColor
				}
				if c != nil && !c.Auto && c.Theme == nil && c.RGB != "" {
					s.Fill.Color = []string{tinted(c.RGB, c.Tint)}
				}
			}
		}
		if ss.Borders != nil && xf.BorderID != nil && *xf.BorderID >= 0 && *xf.BorderID < len(ss.Borders.Border) {
			b := ss.Borders.Border[*xf.BorderID]
			for i := range s.Border {
				line := b.Diagonal
				switch s.Border[i].Type {
				case "left":
					line = b.Left
				case "right":
					line = b.Right
				case "top":
					line = b.Top
				case "bottom":
					line = b.Bottom
				}
				if line != nil && line.Color != nil && line.Color.Theme == nil && line.Color.RGB != "" {
					s.Border[i].Color = tinted(line.Color.RGB, line.Color.Tint)
				}
			}
		}
	}
	if s.Font != nil {
		s.Font.Color = sixDigits(s.Font.Color)
	}
	for i, c := range s.Fill.Color {
		s.Fill.Color[i] = sixDigits(c)
	}
	if s.Fill.Type == "pattern" && len(s.Fill.Color) > 0 && s.Fill.Color[0] == "" {
		s.Fill.Color = nil
	}
	for i := range s.Border {
		if s.Border[i].Color = sixDigits(s.Border[i].Color); s.Border[i].Color == "" {
			s.Border[i].Color = "000000" // Excel's automatic one
		}
	}
	return s, nil
}

// sixDigits is a colour without its transparency, which Excel ignores.
func sixDigits(c string) string {
	c = strings.TrimPrefix(c, "#")
	if len(c) > 6 {
		c = c[len(c)-6:]
	}
	return c
}

func tinted(c string, tint float64) string {
	if c = sixDigits(c); len(c) == 6 && tint != 0 {
		return sixDigits(excelize.ThemeColor(c, tint))
	}
	return c
}
