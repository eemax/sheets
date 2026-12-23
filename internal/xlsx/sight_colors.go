package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// The colours of a workbook as they show (see colors.go for how a file names
// them), with the theme's fonts.

// sightPalette is what a workbook's colours are looked up in.
type sightPalette struct {
	themeColors
	minor sightFace // the font of the theme for text, and for headings
	major sightFace
}

// sightFace is a font of the theme: one for Latin letters, and one for every
// other script, of which Excel takes that of its own language.
type sightFace struct {
	Latin struct {
		Face string `xml:"typeface,attr"`
	} `xml:"latin"`
	Scripts []struct {
		Face string `xml:"typeface,attr"`
	} `xml:"font"`
}

// name is the font a cell shows where the file says it is this one and gives
// name beside it. That may be the one of another script, as Excel in Chinese,
// say, wrote it; any other is what a program left there, and counts for nothing.
func (f sightFace) name(name string) string {
	for _, s := range f.Scripts {
		if s.Face == name && name != "" {
			return name
		}
	}
	return cmp.Or(f.Latin.Face, name)
}

type sightThemeColor struct {
	RGB *struct {
		Val string `xml:"val,attr"`
	} `xml:"srgbClr"`
	Sys *struct {
		Val  string `xml:"val,attr"`
		Last string `xml:"lastClr,attr"`
	} `xml:"sysClr"`
}

func (c sightThemeColor) digits() string {
	switch {
	case c.RGB != nil:
		return sightDigits(c.RGB.Val)
	case c.Sys != nil && c.Sys.Last != "":
		return sightDigits(c.Sys.Last)
	case c.Sys != nil && c.Sys.Val == "window":
		return "FFFFFF"
	case c.Sys != nil && c.Sys.Val == "windowText":
		return "000000"
	}
	return ""
}

// sightPalette reads the theme. A workbook without one has black and white
// only: which colours the others would be is not for the file to say.
func (p *pkg) sightPalette(themePart, stylesPart string) *sightPalette {
	pal := &sightPalette{}
	styles, _ := p.read(stylesPart)
	pal.palette = readThemeColors(nil, styles).palette
	pal.scheme[0], pal.scheme[1] = "FFFFFF", "000000"
	if themePart == "" {
		return pal
	}
	var x struct {
		Colors struct {
			Dk1   sightThemeColor `xml:"dk1"`
			Lt1   sightThemeColor `xml:"lt1"`
			Dk2   sightThemeColor `xml:"dk2"`
			Lt2   sightThemeColor `xml:"lt2"`
			A1    sightThemeColor `xml:"accent1"`
			A2    sightThemeColor `xml:"accent2"`
			A3    sightThemeColor `xml:"accent3"`
			A4    sightThemeColor `xml:"accent4"`
			A5    sightThemeColor `xml:"accent5"`
			A6    sightThemeColor `xml:"accent6"`
			Link  sightThemeColor `xml:"hlink"`
			Going sightThemeColor `xml:"folHlink"`
		} `xml:"themeElements>clrScheme"`
		Major sightFace `xml:"themeElements>fontScheme>majorFont"`
		Minor sightFace `xml:"themeElements>fontScheme>minorFont"`
	}
	if p.decode(themePart, &x) != nil {
		return pal
	}
	c := x.Colors
	all := []sightThemeColor{c.Lt1, c.Dk1, c.Lt2, c.Dk2, c.A1, c.A2, c.A3, c.A4, c.A5, c.A6, c.Link, c.Going}
	for i, t := range all {
		pal.scheme[i] = cmp.Or(t.digits(), pal.scheme[i])
	}
	pal.minor, pal.major = x.Minor, x.Major
	return pal
}

// sightDigits are a colour's six digits, "" for what is none. The two of
// transparency before them count for nothing in a cell.
func sightDigits(v string) string {
	v = strings.ToUpper(strings.TrimPrefix(strings.TrimSpace(v), "#"))
	if len(v) == 8 {
		v = v[2:]
	}
	if len(v) != 6 {
		return ""
	}
	if _, err := strconv.ParseUint(v, 16, 32); err != nil {
		return ""
	}
	return v
}

// color is a colour as #RRGGBB; "" for the automatic one, and for one the file
// does not give.
func (pal *sightPalette) color(c colorRef) string {
	if c.RGB == "" && c.Theme == "" && (c.Indexed == "64" || c.Indexed == "65") {
		return "" // the window's text and background: automatic ones
	}
	if hex := pal.of(&c); hex != "" {
		return "#" + hex
	}
	return ""
}

// sightMix is colour a over b, share of it.
func sightMix(a, b string, share float64) string {
	x, err1 := strconv.ParseUint(strings.TrimPrefix(a, "#"), 16, 32)
	y, err2 := strconv.ParseUint(strings.TrimPrefix(b, "#"), 16, 32)
	if err1 != nil || err2 != nil {
		return ""
	}
	mix := func(shift int) int {
		return int(math.Round(float64(x>>shift&255)*share + float64(y>>shift&255)*(1-share)))
	}
	return fmt.Sprintf("#%02X%02X%02X", mix(16), mix(8), mix(0))
}

// sightPatterns are how much of each pattern is its lines or dots.
var sightPatterns = map[string]float64{
	"darkGray": .75, "mediumGray": .5, "lightGray": .25, "gray125": .125, "gray0625": .0625,
	"darkHorizontal": .5, "darkVertical": .5, "darkDown": .5, "darkUp": .5, "darkGrid": .5, "darkTrellis": .75,
	"lightHorizontal": .25, "lightVertical": .25, "lightDown": .25, "lightUp": .25, "lightGrid": .4375, "lightTrellis": .375,
}

var (
	sightScheme = regexp.MustCompile(`(?s)<((?:[\w.-]+:)?)schemeClr\s+val\s*=\s*["'](\w+)["']\s*(?:/>|>(.*?)</(?:[\w.-]+:)?schemeClr\s*>)`)
	sightChange = regexp.MustCompile(`<(?:[\w.-]+:)?(\w+)(?:\s+val\s*=\s*["'](\d+)["'])?`)
)

// ownColors writes the colours a chart takes from the theme, as Excel stores
// them, as digits, which is how charts are read. One changed in a way not
// known here stays as it was, and reads as none.
func (pal *sightPalette) ownColors(chart []byte) []byte {
	names := []string{"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}
	also := map[string]string{"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
	return sightScheme.ReplaceAllFunc(chart, func(m []byte) []byte {
		g := sightScheme.FindSubmatch(m)
		name := string(g[2])
		if as := also[name]; as != "" {
			name = as
		}
		i := slices.Index(names, name)
		if i < 0 || pal.scheme[i] == "" {
			return m
		}
		hex := pal.scheme[i]
		times, plus := 1.0, 0.0
		for _, c := range sightChange.FindAllSubmatch(g[3], -1) {
			n, _ := strconv.ParseFloat(string(c[2]), 64)
			switch string(c[1]) {
			case "lumMod":
				times *= n / 100000
			case "lumOff":
				plus += n / 100000
			case "alpha":
			default:
				return m
			}
		}
		if times != 1 || plus != 0 {
			v, _ := strconv.ParseUint(hex, 16, 32)
			h, s, l := excelize.RGBToHSL(uint8(v>>16), uint8(v>>8), uint8(v))
			r, g, b := excelize.HSLToRGB(h, s, max(0, min(1, l*times+plus)))
			hex = fmt.Sprintf("%02X%02X%02X", r, g, b)
		}
		return []byte("<" + string(g[1]) + `srgbClr val="` + hex + `"/>`)
	})
}
