package xlsx

import (
	"bytes"
	"maps"
	"regexp"
	"slices"
	"strings"
)

// Excelize writes a part it has read from what it knows of it. A yes or no that is no it
// leaves out, though the format takes many for yes where they are not there (a workbook that
// calculates with the precision shown, fullPrecision="0", would calculate with all); of a
// sheet's protection it writes them all, though most are yes when left out (and a sheet
// locked in few words would be open for its rows, columns and formats); and what it does not
// know it drops, a workbook's password among it. So the settings go back as the file opened
// has them (TestSettingsComeBack goes over all there are).

// setting says of an element what of it goes back.
type setting struct {
	// whole: no command of sheets changes it, so all it says is as it was.
	whole bool
	// lost are attributes excelize does not know, of any value.
	lost string
	// made are those it writes with nothing in them where they were left out.
	made string
	// own: the attributes that, once there are any of them, are a command's: the rest is not
	// of what it wrote.
	own string
}

var sheetSettings = map[string]setting{
	"sheetProtection": {whole: true}, "sheetCalcPr": {whole: true},
	"sheetPr": {}, "tabColor": {own: "rgb theme indexed"}, "outlinePr": {}, "pageSetUpPr": {}, "sheetView": {}, "sheetFormatPr": {},
	"dataValidations": {lost: "disablePrompts xWindow yWindow"}, "dataValidation": {lost: "imeMode", made: "allowBlank"}, "printOptions": {}, "ignoredError": {}, "pageSetup": {}, "headerFooter": {}, "customSheetView": {},
}

var bookSettings = map[string]setting{
	"fileSharing": {whole: true}, "workbookProtection": {whole: true}, "webPublishing": {whole: true},
	"workbookPr": {}, "workbookView": {}, "calcPr": {lost: "concurrentCalc"}, "fileRecoveryPr": {}, "customWorkbookView": {made: "mergeInterval"},
	"definedName": {lost: "xlm"},
}

var styleSettings = map[string]setting{
	"color": {}, "fgColor": {}, "bgColor": {}, "border": {}, "tableStyle": {made: "pivot"},
}

var settingIn = regexp.MustCompile(`\s([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')`)

type settingText struct{ name, value string }

func settingsIn(tag []byte) (out []settingText) {
	for _, m := range settingIn.FindAllSubmatch(tag, -1) {
		v := string(m[2][1 : len(m[2])-1])
		out = append(out, settingText{string(m[1]), strings.ReplaceAll(v, `"`, "&quot;")})
	}
	return out
}

func attrNamed(list []settingText, name string) int {
	return slices.IndexFunc(list, func(a settingText) bool { return a.name == name })
}

// nothing tells whether an attribute says no, or none.
func nothing(v string) bool { return v == "0" || v == "false" || v == "" }

// back is an element's tag as written now, with what goes back of the one it was.
func (s setting) back(was, now []byte) []byte {
	old, cur := settingsIn(was), settingsIn(now)
	out := slices.Clone(cur)
	switch {
	case s.whole:
		out = out[:0]
		for _, a := range cur { // with a prefix: excelize may have named it otherwise
			if strings.Contains(a.name, ":") {
				out = append(out, a)
			}
		}
		for _, a := range old {
			if !strings.Contains(a.name, ":") {
				out = append(out, a)
			}
		}
	default:
		out = slices.DeleteFunc(out, func(a settingText) bool {
			return nothing(a.value) && attrNamed(old, a.name) < 0 && hasWord(s.made, a.name)
		})
		if slices.ContainsFunc(cur, func(a settingText) bool { return hasWord(s.own, a.name) }) {
			break
		}
		for _, a := range old {
			if attrNamed(cur, a.name) < 0 && (nothing(a.value) && !strings.Contains(a.name, ":") || hasWord(s.lost, a.name)) {
				out = append(out, a)
			}
		}
	}
	if slices.Equal(out, cur) {
		return now
	}
	end := bytes.IndexAny(now, " \t\r\n/>")
	b := bytes.Clone(now[:end])
	for _, a := range out {
		b = append(b, ` `+a.name+`="`+a.value+`"`...)
	}
	if bytes.HasSuffix(now, []byte("/>")) {
		return append(b, "/>"...)
	}
	return append(b, '>')
}

func hasWord(list, w string) bool { return slices.Contains(strings.Fields(list), w) }

// tagName is the name of an element's opening tag, without a prefix.
func tagName(tag []byte) string {
	end := bytes.IndexAny(tag, " \t\r\n/>")
	if end < 1 {
		return ""
	}
	name := string(tag[1:end])
	return name[strings.IndexByte(name, ':')+1:]
}

// anyOf is for elements told by their order alone.
func anyOf([]byte) string { return "" }

var tabView = regexp.MustCompile(`<(?:[\w.-]+:)?sheetView\b[^>]*>`)

// selectedTab changes the selection in the first workbook view only.
func selectedTab(sheet []byte, selected bool) []byte {
	head, _ := outsideCells(sheet)
	for _, at := range tabView.FindAllIndex(head, -1) {
		tag := sheet[at[0]:at[1]]
		attrs := settingsIn(tag)
		if id := attrNamed(attrs, "workbookViewId"); id >= 0 && attrs[id].value != "0" {
			continue
		}
		i := attrNamed(attrs, "tabSelected")
		if was := i >= 0 && !nothing(attrs[i].value); was == selected {
			break
		}
		value := ""
		if selected {
			value = "1"
		}
		return slices.Concat(sheet[:at[0]], []byte(setAttr(string(tag), "tabSelected", value)), sheet[at[1]:])
	}
	return sheet
}

// settingsBack puts the settings of an opened part back in the one written now. The elements
// of a name are matched in their order; whichWas and whichNow give a
// word to tell them by, where some may have come or gone since ("": it has none).
func settingsBack(was, now []byte, settings map[string]setting, whichWas, whichNow func(tag []byte) string) []byte {
	type tagAt struct {
		tag []byte
		key string
	}
	find := func(b []byte, which func(tag []byte) string) map[string][]tagAt {
		out := map[string][]tagAt{}
		for _, at := range openTags.FindAllIndex(b, -1) {
			tag := b[at[0]:at[1]]
			if name := tagName(tag); name != "" {
				if _, ok := settings[name]; ok {
					out[name] = append(out[name], tagAt{tag, which(tag)})
				}
			}
		}
		return out
	}
	old, cur := find(was, whichWas), find(now, whichNow)
	if len(old) == 0 {
		return now
	}
	seen := map[string]int{}
	return openTags.ReplaceAllFunc(now, func(tag []byte) []byte {
		name := tagName(tag)
		s, ok := settings[name]
		if !ok {
			return tag
		}
		i := seen[name]
		seen[name]++
		me := cur[name][i]
		var mine []byte
		if me.key == "" {
			if len(old[name]) == len(cur[name]) {
				mine = old[name][i].tag
			}
		} else {
			for _, o := range old[name] {
				if o.key == me.key {
					if mine != nil {
						return tag // two alike
					}
					mine = o.tag
				}
			}
		}
		if mine == nil {
			return tag
		}
		// Excelize drops the default font descent from a sheet it writes.
		// Keep it only where the prefix still has its original meaning.
		if name == "sheetFormatPr" && bytes.Contains(mine, []byte("x14ac:dyDescent")) {
			ns := []byte(`xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"`)
			if bytes.Contains(worksheetTag.Find(was), ns) && bytes.Contains(worksheetTag.Find(now), ns) {
				s.lost = "x14ac:dyDescent"
			}
		}
		return s.back(mine, tag)
	})
}

var pageSetupTag = regexp.MustCompile(`<(?:\w+:)?pageSetup\s[^>]*>`)

// afterPageSetup are the elements of a sheet that stand after how its page is set up.
var afterPageSetup = []string{"headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
	"legacyDrawing", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst", "mc:AlternateContent", "/worksheet"}

// writtenAnew is how excelize ends an element with nothing in it. A sheet it has not read stays
// as the file has it, and Excel and most others write <pageMargins .../>.
var writtenAnew = regexp.MustCompile(`"></[A-Za-z]+>`)

// sheetSettings puts back what a sheet as opened says of itself.
func (pt *patches) sheetSettings(b []byte, sheet string) []byte {
	w := pt.follow[sheet]
	head, tail := outsideCells(b)
	if w == nil || tail == nil || !writtenAnew.Match(head) && !writtenAnew.Match(tail) {
		return b
	}
	p, parts, err := pt.openedPkg()
	if err != nil {
		return b
	}
	was, err := p.readSized(parts[w.home])
	if err != nil {
		return b
	}
	wasHead, wasTail := outsideCells(was)
	over := func(tag []byte) string { // a rule for what is typed, by its cells
		if tagName(tag) != "dataValidation" {
			return ""
		}
		v, _ := attrOf(tag, "sqref")
		return "over " + v
	}
	moved := func(tag []byte) string {
		at := over(tag)
		if sq, ok := strings.CutPrefix(at, "over "); ok {
			if now, ok := w.ranges(sq); ok {
				return "over " + now
			}
		}
		return at
	}
	mid := b[len(head) : len(b)-len(tail)]
	head = settingsBack(wasHead, head, sheetSettings, anyOf, anyOf)
	// Preserve the identity of a validation on its own sheet, never
	// duplicating it on a copy or inventing a namespace binding.
	settings := sheetSettings
	if !w.copied && bytes.Contains(wasTail, []byte("xr:uid")) {
		ns := []byte(`xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"`)
		if bytes.Contains(worksheetTag.Find(wasHead), ns) && bytes.Contains(worksheetTag.Find(head), ns) {
			settings = maps.Clone(sheetSettings)
			dv := settings["dataValidation"]
			dv.lost += " xr:uid"
			settings["dataValidation"] = dv
		}
	}
	tail = settingsBack(wasTail, tail, settings, moved, over)
	if setup := pageSetupTag.Find(wasTail); setup != nil && w.copied && !pageSetupTag.Match(tail) {
		// Excelize copies a sheet without. The printer's own settings stay with the first.
		tag := []byte("<pageSetup")
		for _, a := range settingsIn(setup) {
			if !strings.Contains(a.name, ":") {
				tag = append(tag, ` `+a.name+`="`+a.value+`"`...)
			}
		}
		at := len(tail)
		for _, next := range afterPageSetup {
			if i := bytes.Index(tail, []byte("<"+next)); i >= 0 && i < at {
				at = i
			}
		}
		tail = slices.Concat(tail[:at], tag, []byte("/>"), tail[at:])
	}
	return slices.Concat(head, mid, tail)
}

// bookSettings puts back what the workbook as opened says of itself.
func (pt *patches) bookSettings(b []byte) []byte {
	p, _, err := pt.openedPkg()
	if err != nil {
		return b
	}
	part, _, _, err := p.workbookParts()
	if err != nil {
		return b
	}
	was, err := p.read(part)
	if err != nil {
		return b
	}
	which := func(tag []byte) string {
		if tagName(tag) != "definedName" {
			return ""
		}
		name, _ := attrOf(tag, "name")
		on, _ := attrOf(tag, "localSheetId")
		return name + " " + on
	}
	return settingsBack(was, b, bookSettings, which, which)
}

var (
	lookLists = regexp.MustCompile(`(?s)<(fonts|fills|borders|dxfs|tableStyles)\b[^>]*[^/]>.*?</(?:fonts|fills|borders|dxfs|tableStyles)>`)
	saysNone  = regexp.MustCompile(`\s(?:indexed|outline|table)=["'](?:0|false)["']|<(?:\w+:)?tableStyle\s`)
)

// styleSettings puts back what the looks as opened say.
func (pt *patches) styleSettings(b []byte, part string) []byte {
	p, _, err := pt.openedPkg()
	if err != nil {
		return b
	}
	was, err := p.read(part)
	if err != nil {
		return b
	}
	return looksBack(was, b)
}

// looksBack puts back what a styles part says: a color that is the first of the palette,
// black, is none otherwise. The looks a file has keep their places; new ones follow.
func looksBack(was, b []byte) []byte {
	if bytes.Contains(was, []byte("extLst")) {
		b = cellExtensions(was, b)
	}
	if !saysNone.Match(was) {
		return b
	}
	was, _ = unprefix(was)
	lists := map[string][][]byte{}
	for _, m := range lookLists.FindAllSubmatch(was, -1) {
		if name := string(m[1]); lists[name] == nil {
			lists[name] = itemsOf(m[0], name)
		}
	}
	return lookLists.ReplaceAllFunc(b, func(list []byte) []byte {
		name := string(lookLists.FindSubmatch(list)[1])
		old, i := lists[name], 0
		return eachItem(list, name, func(item []byte) []byte {
			if i++; i > len(old) {
				return item
			}
			return settingsBack(old[i-1], item, styleSettings, anyOf, anyOf)
		})
	})
}

// eachItem passes the items of a list of looks through fn: a font within a rule's look (dxf)
// is of that one.
func eachItem(list []byte, name string, fn func([]byte) []byte) []byte {
	one := strings.TrimSuffix(name, "s")
	re := styleItemOf[one]
	open := openTag.Find(list)
	return append(bytes.Clone(open), re.ReplaceAllFunc(list[len(open):], fn)...)
}

func itemsOf(list []byte, name string) (out [][]byte) {
	eachItem(list, name, func(item []byte) []byte { out = append(out, bytes.Clone(item)); return item })
	return out
}

var styleItemOf = func() map[string]*regexp.Regexp {
	out := map[string]*regexp.Regexp{}
	for _, one := range []string{"font", "fill", "border", "dxf", "tableStyle"} {
		out[one] = regexp.MustCompile(`(?s)<` + one + `(?:\s[^>]*)?/>|<` + one + `(?:\s[^>]*)?>.*?</` + one + `>`)
	}
	return out
}()

// openedPkg is the file as opened.
func (pt *patches) openedPkg() (*pkg, map[string]string, error) {
	if pt.openedAs == nil {
		p, parts, err := openPkg(pt.opened)
		pt.openedAs = &openedAs{p, parts, err}
	}
	return pt.openedAs.p, pt.openedAs.parts, pt.openedAs.err
}

type openedAs struct {
	p     *pkg
	parts map[string]string
	err   error
}

// Cell formats are append-only. Excelize omits the extensions of the
// existing formats, including the link to an in-cell check box. Restore
// those entries at their original indexes in both editors.
func cellExtensions(was, now []byte) []byte {
	was, _ = unprefix(was)
	old, cur := cellXfsEl.FindSubmatch(was), cellXfsEl.FindSubmatchIndex(now)
	if old == nil || cur == nil || !bytes.Contains(old[1], []byte("extLst")) {
		return now
	}
	a, b := old[1], now[cur[2]:cur[3]]
	var out bytes.Buffer
	out.Write(now[:cur[2]])
	for len(a) > 0 && len(b) > 0 {
		x, y := xfEl.FindSubmatchIndex(a), xfEl.FindSubmatchIndex(b)
		if x == nil || y == nil {
			break
		}
		source := a[x[2]:x[3]]
		if bytes.Contains(source, []byte("extLst")) {
			out.Write(withInheritedNamespaces(source, now, was))
		} else {
			out.Write(b[:y[1]])
		}
		a, b = a[x[1]:], b[y[1]:]
	}
	out.Write(b)
	out.Write(now[cur[3]:])
	return out.Bytes()
}
