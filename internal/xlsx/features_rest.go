package xlsx

import (
	"bytes"
	"encoding/xml"
	"html"
	"maps"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

// Rest counts what a workbook holds that Features does not list, by what it
// is: merged cells, protection, frozen panes, macros. It counts them for each
// sheet, by its name, and for the workbook itself (""). Told from two versions,
// it shows what one has less of, so that a report on features never passes over
// a kind it does not compare. What it has no name for is counted under the name
// the file gives it.
func Rest(data []byte) (map[string]map[string]int, error) {
	p, sheets, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	out := map[string]map[string]int{"": {}}
	partOf := map[string]bool{}
	var styles []byte
	for name, part := range sheets {
		b, err := p.readSized(part)
		if err != nil {
			return nil, err
		}
		b, _ = unprefix(b)
		partOf[strings.ToLower(part)] = true
		out[name] = map[string]int{}
		head, tail := outsideCells(b)
		countRest(append(append(make([]byte, 0, len(head)+len(tail)), head...), tail...), out[name])
		countRows(b[len(head):len(b)-len(tail)], out[name])
		if out[name][protected] > 0 {
			for part := range p.files {
				if styles == nil && path.Base(part) == "styles.xml" {
					if styles, err = p.read(part); err != nil {
						return nil, err
					}
					styles, _ = unprefix(styles)
				}
			}
			countLocked(b[len(head):len(b)-len(tail)], styles, out[name])
		}
	}
	for name := range p.files {
		if strings.HasSuffix(name, "/") || partOf[name] {
			continue
		}
		switch dir, base := path.Dir(name), path.Base(name); {
		case base == "workbook.xml":
			b, err := p.read(name)
			if err != nil {
				return nil, err
			}
			b, _ = unprefix(b)
			countRest(b, out[""])
			countPrinted(b, out)
			for _, tag := range sheetEl.FindAll(b, -1) {
				name, _ := tagAttr(tag, "name")
				if state, _ := tagAttr(tag, "state"); state != "" && state != "visible" && out[html.UnescapeString(name)] != nil {
					out[html.UnescapeString(name)]["hidden sheets"]++
				}
			}
		default:
			if kind := restPart(dir, base); kind != "" {
				out[""][kind]++
			}
		}
	}
	return out, nil
}

// countPrinted counts the names Excel keeps for itself: what of a sheet is
// printed, and on every page (its filter's is told with the filter). One whose
// cells are all gone is none.
func countPrinted(book []byte, out map[string]map[string]int) {
	var x struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
		} `xml:"sheets>sheet"`
		Names []struct {
			Name  string `xml:"name,attr"`
			Sheet string `xml:"localSheetId,attr"`
			Ref   string `xml:",chardata"`
		} `xml:"definedNames>definedName"`
	}
	if xml.Unmarshal(book, &x) != nil {
		return
	}
	for _, n := range x.Names {
		if len(n.Name) < 6 || !strings.EqualFold(n.Name[:6], "_xlnm.") || strings.EqualFold(n.Name, "_xlnm._FilterDatabase") {
			continue
		}
		if ref := strings.TrimSpace(n.Ref); ref == "" || strings.Contains(ref, "#REF!") && !cellsLeft.MatchString(ref) {
			continue
		}
		what := strings.ToLower(strings.ReplaceAll(n.Name[6:], "_", " "))
		switch what {
		case "print area":
			what = "print areas"
		case "criteria", "extract":
			what = "advanced filter ranges"
		}
		on := ""
		if i, err := strconv.Atoi(n.Sheet); err == nil && i >= 0 && i < len(x.Sheets) && out[x.Sheets[i].Name] != nil {
			on = x.Sheets[i].Name
		}
		out[on][what]++
	}
}

var (
	cellsLeft    = regexp.MustCompile(`!\$?[A-Za-z0-9]`)
	rowTag       = regexp.MustCompile(`<row\b[^>]*>`)
	hiddenLine   = regexp.MustCompile(`\shidden="(?:1|true)"`)
	outlinedLine = regexp.MustCompile(`\soutlineLevel="[1-9]"`)
)

// countRows counts the rows of a sheet hidden and grouped.
func countRows(cells []byte, out map[string]int) {
	if !bytes.Contains(cells, []byte("hidden=")) && !bytes.Contains(cells, []byte("outlineLevel=")) {
		return
	}
	for _, tag := range rowTag.FindAll(cells, -1) {
		if hiddenLine.Match(tag) {
			out["hidden rows"]++
		}
		if outlinedLine.Match(tag) {
			out["grouped rows"]++
		}
	}
}

// countDeep counts what is within an element that is not counted itself: how
// a sheet is seen and printed, its columns, locks, and how the workbook
// calculates. A setting written out as Excel takes it anyway is not one.
func countDeep(t xml.StartElement, out map[string]int) {
	at := map[string]string{}
	for _, a := range t.Attr {
		at[a.Name.Local] = a.Value
	}
	on := func(name string) bool { return at[name] == "1" || at[name] == "true" }
	off := func(name string) bool { return at[name] == "0" || at[name] == "false" }
	count := func(is bool, what string) {
		if is {
			out[what]++
		}
	}
	switch t.Name.Local {
	case "pane":
		if strings.HasPrefix(at["state"], "frozen") {
			out["frozen panes"]++
		} else {
			out["split panes"]++
		}
	case "sheetView":
		count(off("showGridLines"), "gridlines turned off")
		count(off("showRowColHeaders"), "headings turned off")
		count(off("showZeros"), "zeros hidden")
		count(off("showOutlineSymbols"), "outline symbols hidden")
		count(on("rightToLeft"), "right-to-left sheets")
		count(on("showFormulas"), "formulas shown")
	case "tabColor":
		out["tab colors"]++
	case "outlinePr":
		count(off("summaryBelow"), "summary rows above")
		count(off("summaryRight"), "summary columns on the left")
	case "pageSetUpPr":
		count(on("fitToPage"), "fit to page")
	case "sheetFormatPr":
		count(on("zeroHeight"), "rows hidden by default")
	case "sheetProtection":
		count(on("sheet") || on("content"), protected)
		count(at["password"]+at["hashValue"] != "", "protection passwords")
		if on("sheet") {
			for k, what := range lockedUnlessSaid {
				count(!off(k), "locks on "+what)
			}
			for k, what := range lockedIfSaid {
				count(on(k), "locks on "+what)
			}
		}
	case "protectedRange":
		count(at["password"]+at["hashValue"]+at["securityDescriptor"] != "", "protection passwords")
	case "workbookProtection":
		count(on("lockStructure"), "locks on the workbook's sheets")
		count(on("lockWindows"), "locks on the workbook's windows")
		count(on("lockRevision"), "locks on the workbook's revisions")
		count(at["revisionsPassword"]+at["revisionsHashValue"] != "", "protection passwords")
		count(at["workbookPassword"]+at["workbookHashValue"] != "", "protection passwords")
	case "printOptions":
		for _, k := range []string{"horizontalCentered", "verticalCentered", "headings", "gridLines"} {
			count(on(k), "print options")
		}
	case "pageSetup":
		for k, usual := range pageUsual {
			v := at[k]
			count(v != "" && !slices.Contains(usual, v), "page setup settings")
		}
	case "calcPr":
		count(on("iterate"), "iterative calculation")
		count(at["calcMode"] == "manual" || at["calcMode"] == "autoNoTable", "manual calculation")
		count(off("fullPrecision"), "precision as displayed")
	case "workbookPr":
		count(on("date1904"), "1904 dates")
	case "col":
		from, _ := strconv.Atoi(at["min"])
		to, _ := strconv.Atoi(at["max"])
		if on("hidden") {
			out["hidden columns"] += to - from + 1
		}
		if at["outlineLevel"] != "" && at["outlineLevel"] != "0" {
			out["grouped columns"] += to - from + 1
		}
	}
}

const protected = "sheet protection"

// lockedUnlessSaid is what nobody may do on a protected sheet unless it says no to the lock,
// and lockedIfSaid what only where it says yes, each lock by its name in the file.
var (
	lockedUnlessSaid = map[string]string{"formatCells": "formatting cells", "formatColumns": "formatting columns", "formatRows": "formatting rows",
		"insertColumns": "inserting columns", "insertRows": "inserting rows", "insertHyperlinks": "inserting links",
		"deleteColumns": "deleting columns", "deleteRows": "deleting rows", "sort": "sorting", "autoFilter": "filtering", "pivotTables": "pivot tables"}
	lockedIfSaid = map[string]string{"objects": "editing drawings", "scenarios": "editing scenarios",
		"selectLockedCells": "selecting locked cells", "selectUnlockedCells": "selecting unlocked cells"}
)

// The cells of a protected sheet that hold something, by whether they are locked, and its
// formulas by whether they are hidden. Of the first of each pair there are fewer where rows
// went, which opens nothing: it is told where there are more of the second.
const (
	lockedCells, openCells      = "locked cells", "unlocked cells"
	hiddenFormulas, seeFormulas = "hidden formulas of protected cells", "formulas of protected cells in sight"
)

var laidOpen = map[string]string{lockedCells: openCells, hiddenFormulas: seeFormulas}

var (
	cellFormatsIn = regexp.MustCompile(`(?s)<cellXfs\b.*?</cellXfs>`)
	cellFormat    = regexp.MustCompile(`(?s)<xf\b[^>]*?(?:/>|>.*?</xf>)`)
	cellLock      = regexp.MustCompile(`<protection\b[^>]*>`)
	cellWithin    = regexp.MustCompile(`<c\b([^>]*[^/>]|)>\s*(<f\b)?`)
)

// countLocked counts the cells of a protected sheet: styles are the workbook's.
func countLocked(cells, styles []byte, out map[string]int) {
	type lock struct{ open, hidden bool }
	var locks []lock
	for _, xf := range cellFormat.FindAll(cellFormatsIn.Find(styles), -1) {
		a := attrsOf(string(cellLock.Find(xf)))
		locks = append(locks, lock{a["locked"] == "0" || a["locked"] == "false", a["hidden"] == "1" || a["hidden"] == "true"})
	}
	for _, m := range cellWithin.FindAllSubmatch(cells, -1) {
		s, _ := tagAttr(m[0], "s")
		i, _ := strconv.Atoi(s)
		var l lock
		if i >= 0 && i < len(locks) {
			l = locks[i]
		}
		out[map[bool]string{false: lockedCells, true: openCells}[l.open]]++
		if len(m[2]) > 0 {
			out[map[bool]string{false: seeFormulas, true: hiddenFormulas}[l.hidden]]++
		}
	}
}

// pageUsual are the settings of a page, with what Excel takes when one is not
// there. The rest is the printer's.
var pageUsual = map[string][]string{
	"paperSize": {"1"}, "scale": {"100"}, "fitToWidth": {"1"}, "fitToHeight": {"1"}, "orientation": {"default", "portrait"}, "pageOrder": {"downThenOver"},
	"firstPageNumber": {"1"}, "useFirstPageNumber": {"0", "false"}, "blackAndWhite": {"0", "false"}, "draft": {"0", "false"}, "cellComments": {"none"}, "errors": {"displayed"},
}

// restDeep are the elements of a sheet and of the workbook that countDeep
// looks into.
var restDeep = map[string]bool{"sheetViews": true, "sheetPr": true, "cols": true, "sheetFormatPr": true, "sheetProtection": true, "protectedRanges": true, "printOptions": true, "pageSetup": true,
	"workbookProtection": true, "calcPr": true, "workbookPr": true}

// Fewer lists what after has less of than before, as Rest counts them.
type Fewer struct {
	What   string   `json:"what"`
	Before int      `json:"before"`
	After  int      `json:"after"`
	Sheets []string `json:"sheets,omitempty"` // as named after
}

// FewerThan compares two counts of Rest. now gives a sheet's name after, false
// for one removed: that is told elsewhere, and what was on it went with it.
func FewerThan(before, after map[string]map[string]int, now func(sheet string) (string, bool)) []Fewer {
	kinds := map[string]*Fewer{}
	for _, sheet := range slices.Sorted(maps.Keys(before)) {
		as := ""
		if sheet != "" {
			var ok bool
			if as, ok = now(sheet); !ok {
				continue
			}
		}
		for k, n := range before[sheet] {
			has := after[as][k]
			if has >= n || slices.Contains([]string{openCells, seeFormulas}, k) {
				continue
			}
			if strings.HasPrefix(k, "locks on ") && before[sheet][protected] > 0 && after[as][protected] == 0 {
				continue // all of them went with the protection, which is told
			}
			if open, ok := laidOpen[k]; ok && (after[as][protected] == 0 || after[as][open] <= before[sheet][open]) {
				continue // the sheet's protection is told, or they went
			}
			f := kinds[k]
			if f == nil {
				f = &Fewer{What: k}
				kinds[k] = f
			}
			f.Before, f.After = f.Before+n, f.After+has
			if as != "" {
				f.Sheets = append(f.Sheets, as)
			}
		}
	}
	var out []Fewer
	for _, k := range slices.Sorted(maps.Keys(kinds)) {
		out = append(out, *kinds[k])
	}
	return out
}

// restElements names the children of a sheet and of the workbook that are
// counted; "" is one Features compares, one of restDeep, or one left out, which
// docs/what-follows.md and the guide name.
var restElements = map[string]string{
	"dimension": "", "sheetViews": "", "sheetFormatPr": "", "cols": "", "sheetData": "", "phoneticPr": "", "sheetPr": "",
	"conditionalFormatting": "", "dataValidations": "", "hyperlinks": "", "autoFilter": "", "drawing": "", "legacyDrawing": "drawings of notes and controls",
	"tableParts": "", "protectedRanges": "", "scenarios": "", "rowBreaks": "", "colBreaks": "", "controls": "", "AlternateContent": "",
	"sparklineGroups": "", "conditionalFormattings": "", "slicerList": "slicers shown",
	"fileVersion": "", "workbookPr": "", "bookViews": "", "sheets": "", "calcPr": "", "definedNames": "", "pivotCaches": "",
	"fileRecoveryPr": "", "absPath": "", "calcFeatures": "", "slicerCaches": "", "revisionPtr": "", "xcalcf": "",
	"mergeCells": "merged cells", "ignoredErrors": "ignored errors", "cellWatches": "cell watches", "customSheetViews": "custom views",
	"dataConsolidate": "consolidation sources", "smartTags": "smart tags", "webPublishItems": "web publishing items",
	"oleObjects": "embedded objects", "sheetCalcPr": "",
	"sortState": "recorded sorts", "pageMargins": "page margins",
	"headerFooter": "", "picture": "background pictures", "legacyDrawingHF": "header pictures",
	"drawingHF": "header pictures", "fileSharing": "write protection",
	"externalReferences": "links to workbooks", "customWorkbookViews": "custom workbook views", "oleSize": "ranges shown when embedded", "webExtensions": "add-in ranges",
	"timelineRefs": "timelines", "timelineCacheRefs": "", "functionGroups": "function groups", "webPublishing": "web publishing settings", "webPublishObjects": "web publishing items",
	"dataModel": "data models",
}

// eachCounted are the lists whose items count, one by one.
var eachCounted = map[string]bool{"mergeCells": true, "ignoredErrors": true, "cellWatches": true, "customSheetViews": true, "smartTags": true,
	"webPublishItems": true, "oleObjects": true, "externalReferences": true, "webExtensions": true, "timelineRefs": true, "slicerList": true, "webPublishObjects": true}

// countRest adds what a sheet's (its cells left out) or a workbook's part
// holds to the counts.
func countRest(b []byte, out map[string]int) {
	d := xml.NewDecoder(bytes.NewReader(b))
	d.Strict = false
	var open []string
	for {
		t, err := d.RawToken()
		if err != nil {
			return
		}
		switch t := t.(type) {
		case xml.CharData: // a header or footer without a text is none
			if n := len(open); n == 3 && open[1] == "headerFooter" && len(bytes.TrimSpace(t)) > 0 {
				out["headers and footers"]++
			}
		case xml.EndElement:
			if len(open) > 0 {
				open = open[:len(open)-1]
			}
		case xml.StartElement:
			open = append(open, t.Name.Local)
			// A child of the root, or of an extension in its list; the
			// newer and older ways to say one thing are looked into.
			var in []string
			for _, n := range open[1:] {
				switch n {
				case "extLst", "ext", "AlternateContent", "Choice":
				default:
					in = append(in, n)
				}
			}
			if len(in) == 0 || open[len(open)-1] != in[len(in)-1] {
				continue
			}
			if restDeep[in[0]] {
				countDeep(t, out)
				continue
			}
			kind, known := restElements[in[0]]
			if !known {
				kind = in[0]
			}
			switch {
			case kind == "" || slices.Contains(open, "Fallback"):
			case in[0] == "dataConsolidate":
				if t.Name.Local == "dataRef" {
					out[kind]++
				}
			case eachCounted[in[0]] && len(in) == 2, !eachCounted[in[0]] && len(in) == 1:
				out[kind]++
			}
		}
	}
}

// restPart names a part of the package that Features says nothing of; "" for
// one it reads, one that belongs to what it lists, and one that any program
// makes again (styles, texts, the order of calculation).
func restPart(dir, base string) string {
	switch {
	case base == "vbaproject.bin":
		return "macro projects"
	case base == "connections.xml":
		return "lists of data connections"
	case base == "xmlmaps.xml":
		return "XML maps"
	case !strings.HasPrefix(dir, "xl/"):
		if strings.HasPrefix(dir, "customxml") && strings.HasPrefix(base, "item") && !strings.HasPrefix(base, "itemprops") {
			return "custom XML parts"
		}
		return ""
	case strings.HasSuffix(dir, "/_rels"):
		return ""
	}
	switch top := strings.SplitN(dir, "/", 3)[1]; top {
	case "worksheets", "chartsheets", "drawings", "charts", "media", "tables", "pivottables", "pivotcache", "slicers", "slicercaches", "ctrlprops", "activex",
		"theme", "printersettings", "persons", "externallinks", "diagrams", "ink", "richdata", "timelinecaches", "timelines", "comments":
		return ""
	case "embeddings":
		return "embedded files"
	case "threadedcomments":
		return "sheets with comment threads"
	case "querytables":
		return "query tables"
	case "namedsheetviews":
		return "sheets with saved views"
	case "webextensions":
		return "add-in parts"
	case "macrosheets", "dialogsheets", "revisions", "model":
		return map[string]string{"macrosheets": "macro sheets", "dialogsheets": "dialog sheets", "revisions": "change history parts", "model": "data model parts"}[top]
	default:
		return top + " parts"
	}
}
