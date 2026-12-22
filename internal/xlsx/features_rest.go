package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"path"
	"slices"
	"sort"
	"strings"
)

// Rest counts what a workbook holds that Features does not list, by what it
// is: merged cells, protection, print settings, macros. Told from two
// versions, it shows what one has less of, so that a report on features never
// passes over a kind it does not compare. What it has no name for is counted
// under the name the file gives it.
func Rest(data []byte) (map[string]int, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	out := map[string]int{}
	for name := range p.files {
		if strings.HasSuffix(name, "/") {
			continue
		}
		switch dir, base := path.Dir(name), path.Base(name); {
		case strings.HasSuffix(dir, "worksheets") || strings.HasSuffix(dir, "chartsheets"):
			b, err := p.readSized(name)
			if err != nil {
				return nil, err
			}
			out[restSheets]++
			head, tail := outsideCells(b)
			countRest(append(append(make([]byte, 0, len(head)+len(tail)), head...), tail...), out)
		case base == "workbook.xml":
			b, err := p.read(name)
			if err != nil {
				return nil, err
			}
			countRest(b, out)
		default:
			if kind := restPart(dir, base); kind != "" {
				out[kind]++
			}
		}
	}
	return out, nil
}

// Fewer lists what after has less of than before, as Rest counts them.
type Fewer struct {
	What   string `json:"what"`
	Before int    `json:"before"`
	After  int    `json:"after"`
}

// restSheets counts the sheets, for what every sheet has.
const (
	restSheets  = "sheets"
	restMargins = "page margins"
)

// FewerThan compares two counts of Rest. Sheets removed are told elsewhere,
// and take with them the page margins every program writes for a sheet.
func FewerThan(before, after map[string]int) []Fewer {
	var out []Fewer
	for k, n := range before {
		if k == restSheets || k == restMargins && n-after[k] <= before[restSheets]-after[restSheets] {
			continue
		}
		if after[k] < n {
			out = append(out, Fewer{What: k, Before: n, After: after[k]})
		}
	}
	sort.Slice(out, func(i, j int) bool { return out[i].What < out[j].What })
	return out
}

// restElements names the children of a sheet and of the workbook that are
// counted; "" is one Features compares, or that says nothing a person made
// (what is selected, which version of Excel wrote it).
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
	"sortState": "", "printOptions": "print options", "pageMargins": restMargins, "pageSetup": "page setup",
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
	case "drawings", "charts", "media", "tables", "pivottables", "pivotcache", "slicers", "slicercaches", "ctrlprops", "activex",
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
