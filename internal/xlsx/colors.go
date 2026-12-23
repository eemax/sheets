package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"math"
	"strconv"
	"strings"
)

// A colour in a file is written one of four ways: outright (rgb), as a place
// in the theme or in a palette (theme, indexed), either with a tint that makes
// it lighter or darker, or left to the system (auto). Here each is read as the
// six digits Excel shows.

// themeColors are what a workbook's colours are read by.
type themeColors struct {
	scheme  [12]string // by the number a file gives: text and background swapped, as Excel reads them
	palette []string   // the workbook's own indexed colours, where it has any
}

// colorRef is a colour as a file writes it.
type colorRef struct {
	Auto    string `xml:"auto,attr"`
	RGB     string `xml:"rgb,attr"`
	Theme   string `xml:"theme,attr"`
	Tint    string `xml:"tint,attr"`
	Indexed string `xml:"indexed,attr"`
}

// schemeAt are the theme's colours by the number a cell's format gives them.
var schemeAt = map[string]int{"lt1": 0, "dk1": 1, "lt2": 2, "dk2": 3, "accent1": 4, "accent2": 5, "accent3": 6,
	"accent4": 7, "accent5": 8, "accent6": 9, "hlink": 10, "folHlink": 11}

// readThemeColors reads the theme and the styles part, either of which may be
// missing (nil).
func readThemeColors(theme, styles []byte) themeColors {
	var t themeColors
	dec := xml.NewDecoder(bytes.NewReader(theme))
	at, in := -1, false
	for {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		if end, ok := tok.(xml.EndElement); ok && end.Name.Local == "clrScheme" {
			break
		}
		el, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		if el.Name.Local == "clrScheme" {
			in = true
		} else if n, ok := schemeAt[el.Name.Local]; ok && in {
			at = n
		} else if in && at >= 0 && t.scheme[at] == "" {
			for _, a := range el.Attr {
				// A system colour gives what it was when the file was saved.
				if el.Name.Local == "srgbClr" && a.Name.Local == "val" || el.Name.Local == "sysClr" && a.Name.Local == "lastClr" {
					t.scheme[at] = strings.ToUpper(sixDigits(a.Value))
				}
			}
		}
	}
	if i := bytes.Index(styles, []byte("indexedColors>")); i >= 0 {
		dec := xml.NewDecoder(bytes.NewReader(styles[i+len("indexedColors>"):]))
		for {
			tok, err := dec.RawToken()
			if err != nil {
				break
			}
			if end, ok := tok.(xml.EndElement); ok && end.Name.Local == "indexedColors" {
				break
			}
			if el, ok := tok.(xml.StartElement); ok && el.Name.Local == "rgbColor" {
				c := ""
				for _, a := range el.Attr {
					if a.Name.Local == "rgb" {
						c = strings.ToUpper(sixDigits(a.Value))
					}
				}
				t.palette = append(t.palette, c)
			}
		}
	}
	return t
}

// of reads a colour as a file writes it; nil is none.
func (t themeColors) of(c *colorRef) string {
	if c == nil || truthy(c.Auto) {
		return ""
	}
	return t.hex(c.RGB, c.Theme, c.Tint, c.Indexed)
}

// hex is a colour's six digits, given its attributes as the file has them; ""
// where the file does not say, or names a colour that is not there.
func (t themeColors) hex(rgb, theme, tint, indexed string) string {
	c := ""
	switch {
	case theme != "":
		if n, err := strconv.Atoi(theme); err == nil && n >= 0 && n < len(t.scheme) {
			c = t.scheme[n]
		}
	case rgb != "":
		c = strings.ToUpper(sixDigits(rgb))
	case indexed != "":
		n, err := strconv.Atoi(indexed)
		switch {
		case err != nil || n < 0:
		case n < len(t.palette):
			c = t.palette[n]
		case n < len(indexedColors):
			c = indexedColors[n]
		case n == 64 || n == 81:
			c = "000000" // the system's text colour
		case n == 65:
			c = "FFFFFF" // and its background
		}
	}
	if len(c) != 6 {
		return ""
	}
	if _, err := strconv.ParseUint(c, 16, 32); err != nil {
		return ""
	}
	if v, err := strconv.ParseFloat(tint, 64); err == nil && v != 0 {
		return tintedAsExcel(c, v)
	}
	return c
}

// tintedAsExcel makes a colour lighter (tint above 0) or darker, in whole
// steps of hue, lightness and saturation from 0 to 240, as Windows counts them
// and Excel with it: reckoned in fractions, most of its own swatches come out
// one off (D9E2F3 for its D9E1F2).
func tintedAsExcel(c string, tint float64) string {
	const steps, full = 240, 255
	v, _ := strconv.ParseUint(c, 16, 32)
	r, g, b := int(v>>16), int(v>>8&255), int(v&255)
	hi, lo := max(r, g, b), min(r, g, b)
	l := ((hi+lo)*steps + full) / (2 * full)
	h, s := steps*2/3, 0
	if d := hi - lo; d > 0 {
		if l <= steps/2 {
			s = (d*steps + (hi+lo)/2) / (hi + lo)
		} else {
			s = (d*steps + (2*full-hi-lo)/2) / (2*full - hi - lo)
		}
		off := func(x int) int { return ((hi-x)*(steps/6) + d/2) / d }
		switch hi {
		case r:
			h = off(b) - off(g)
		case g:
			h = steps/3 + off(r) - off(b)
		default:
			h = 2*steps/3 + off(g) - off(r)
		}
		h = (h + steps) % steps
	}
	// A tint is kept in steps of 1/32767 (0.79998 for 0.8), hence the 0.01.
	tint = max(-1, min(1, tint))
	if tint < 0 {
		l = int(math.Floor(float64(l)*(1+tint) + 0.01))
	} else {
		l = int(math.Floor(float64(l)*(1-tint) + steps - steps*(1-tint) + 0.01))
	}
	if s == 0 {
		x := (l*full + steps/2) / steps
		return fmt.Sprintf("%02X%02X%02X", x, x, x)
	}
	top := (l*(steps+s) + steps/2) / steps
	if l > steps/2 {
		top = l + s - (l*s+steps/2)/steps
	}
	low := 2*l - top
	part := func(h int) int {
		h = (h + steps) % steps
		x := low
		switch {
		case h < steps/6:
			x = low + ((top-low)*h+steps/12)/(steps/6)
		case h < steps/2:
			x = top
		case h < steps*2/3:
			x = low + ((top-low)*(steps*2/3-h)+steps/12)/(steps/6)
		}
		return max(0, min(full, (x*full+steps/2)/steps))
	}
	return fmt.Sprintf("%02X%02X%02X", part(h+steps/3), part(h), part(h-steps/3))
}

// indexedColors are the 64 colours Excel numbers: eight, the same again, and
// the 48 of its old palette.
var indexedColors = strings.Fields(`
	000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF
	000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF
	800000 008000 000080 808000 800080 008080 C0C0C0 808080
	9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF
	000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF
	00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99
	3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696
	003366 339966 003300 333300 993300 993366 333399 333333`)
