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

var (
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
// a sheet is seen, and its columns.
func countDeep(t xml.StartElement, out map[string]int) {
	at := map[string]string{}
	for _, a := range t.Attr {
		at[a.Name.Local] = a.Value
	}
	on := func(name string) bool { return at[name] == "1" || at[name] == "true" }
	switch t.Name.Local {
	case "pane":
		if strings.HasPrefix(at["state"], "frozen") {
			out["frozen panes"]++
		} else {
			out["split panes"]++
		}
	case "sheetView":
		if v, ok := at["showGridLines"]; ok && (v == "0" || v == "false") {
			out["gridlines turned off"]++
		}
	case "tabColor":
		out["tab colors"]++
	case "pageSetUpPr":
		if on("fitToPage") {
			out["fit to page"]++
		}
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

// restDeep are the elements of a sheet that countDeep looks into.
var restDeep = map[string]bool{"sheetViews": true, "sheetPr": true, "cols": true}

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
			if has >= n {
				continue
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
// docs/what-follows.md and the guide name: the size of columns and rows, what is
// selected, the zoom, and what the program that wrote the file says of itself.
var restElements = map[string]string{
	"dimension": "", "sheetViews": "", "sheetFormatPr": "", "cols": "", "sheetData": "", "phoneticPr": "", "sheetPr": "",
	"conditionalFormatting": "", "dataValidations": "", "hyperlinks": "", "autoFilter": "", "drawing": "", "legacyDrawing": "drawings of notes and controls",
	"tableParts": "", "protectedRanges": "", "scenarios": "", "rowBreaks": "", "colBreaks": "", "controls": "", "AlternateContent": "",
	"sparklineGroups": "", "conditionalFormattings": "", "slicerList": "slicers shown",
	"fileVersion": "", "workbookPr": "", "bookViews": "", "sheets": "", "calcPr": "", "definedNames": "", "pivotCaches": "",
	"fileRecoveryPr": "", "absPath": "", "calcFeatures": "", "slicerCaches": "", "revisionPtr": "", "xcalcf": "",
	"mergeCells": "merged cells", "ignoredErrors": "ignored errors", "cellWatches": "cell watches", "customSheetViews": "custom views",
	"dataConsolidate": "consolidation sources", "smartTags": "smart tags", "webPublishItems": "web publishing items",
	"oleObjects": "embedded objects", "sheetProtection": "sheet protection", "sheetCalcPr": "",
	"sortState": "", "printOptions": "print options", "pageMargins": "page margins", "pageSetup": "page setup",
	"headerFooter": "headers and footers", "picture": "background pictures", "legacyDrawingHF": "header pictures",
	"drawingHF": "header pictures", "workbookProtection": "workbook protection", "fileSharing": "write protection",
	"externalReferences": "links to workbooks", "customWorkbookViews": "", "oleSize": "", "webExtensions": "add-in ranges",
	"timelineRefs": "timelines", "timelineCacheRefs": "", "functionGroups": "", "webPublishing": "", "webPublishObjects": "web publishing items",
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
