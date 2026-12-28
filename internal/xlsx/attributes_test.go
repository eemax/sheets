package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A setting that a file leaves out has the value the format gives it, and that is not
// always none: a sheet locked in the short form has its formats, rows and columns locked,
// a cell is locked, gridlines show. So what an edit has no business with comes back as it
// came: what was left out stays out, and what was said is said.

// settings are the parts of a workbook, each element with every attribute the format has for it:
// [name] or [name:kind] is one that may be left out. The kinds: b yes or no, n a number, or
// words of which the first is taken.
var settings = map[string]string{
	"xl/workbook.xml": `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<fileVersion [appName:xl] [lastEdited:7] [lowestEdited:6] [rupBuild:22228] [codeName:{37E998C4-C9E5-D4B9-71C8-EB1FF731991C}]/>
<fileSharing [readOnlyRecommended:b] [userName:someone] [reservationPassword:CC1A] [algorithmName:SHA-512] [hashValue:AAAA] [saltValue:BBBB] [spinCount:n]/>
<workbookPr [showObjects:placeholders] [showBorderUnselectedTables:b] [filterPrivacy:b] [promptedSolutions:b] [showInkAnnotation:b] [backupFile:b] [saveExternalLinkValues:b] [updateLinks:never] [codeName:ThisWorkbook] [hidePivotFieldList:b] [showPivotChartFilter:b] [allowRefreshQuery:b] [publishItems:b] [checkCompatibility:b] [autoCompressPictures:b] [refreshAllConnections:b] [defaultThemeVersion:166925]/>
<workbookProtection [workbookPassword:CC1A] [revisionsPassword:CC1B] [lockStructure:b] [lockWindows:b] [lockRevision:b] [revisionsAlgorithmName:SHA-512] [revisionsHashValue:AAAA] [revisionsSaltValue:BBBB] [revisionsSpinCount:n] [workbookAlgorithmName:SHA-512] [workbookHashValue:CCCC] [workbookSaltValue:DDDD] [workbookSpinCount:n]/>
<bookViews><workbookView [minimized:b] [showHorizontalScroll:b] [showVerticalScroll:b] [showSheetTabs:b] [xWindow:n] [yWindow:n] [windowWidth:n] [windowHeight:n] [tabRatio:n] [autoFilterDateGrouping:b]/></bookViews>
<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>
<definedNames><definedName name="Rate" [comment:said] [customMenu:m] [description:d] [help:h] [statusBar:s] [hidden:b] [function:b] [vbProcedure:b] [xlm:b] [functionGroupId:n] [shortcutKey:k] [publishToServer:b] [workbookParameter:b]>S!$A$1</definedName></definedNames>
<calcPr calcId="191029" [calcMode:manual] [refMode:R1C1] [iterate:b] [iterateCount:n] [iterateDelta:0.5] [fullPrecision:b] [calcCompleted:b] [calcOnSave:b] [concurrentCalc:b] [concurrentManualCount:n]/>
<customWorkbookViews><customWorkbookView name="Mine" guid="{37E998C4-C9E5-D4B9-71C8-EB1FF731991C}" windowWidth="900" windowHeight="600" activeSheetId="1" [autoUpdate:b] [mergeInterval:n] [changesSavedWin:b] [onlySync:b] [personalView:b] [includePrintSettings:b] [includeHiddenRowCol:b] [maximized:b] [minimized:b] [showHorizontalScroll:b] [showVerticalScroll:b] [showSheetTabs:b] [xWindow:n] [yWindow:n] [tabRatio:n] [showFormulaBar:b] [showStatusbar:b] [showComments:commIndAndComment] [showObjects:placeholders]/></customWorkbookViews>
<webPublishing [css:b] [thicket:b] [longFileNames:b] [vml:b] [allowPng:b] [targetScreenSize:1024x768] [dpi:n] [codePage:n] [characterSet:x]/>
<fileRecoveryPr [autoRecover:b] [crashSave:b] [dataExtractLoad:b] [repairLoad:b]/>
</workbook>`,
	"xl/worksheets/sheet1.xml": `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr [syncHorizontal:b] [syncVertical:b] [syncRef:B2] [transitionEvaluation:b] [transitionEntry:b] [published:b] [codeName:Sheet9] [enableFormatConditionsCalculation:b]><tabColor [auto:b] [indexed:n] [tint:0.5]/><outlinePr [applyStyles:b] [summaryBelow:b] [summaryRight:b] [showOutlineSymbols:b]/><pageSetUpPr [autoPageBreaks:b] [fitToPage:b]/></sheetPr>
<sheetViews><sheetView workbookViewId="0" [windowProtection:b] [showFormulas:b] [showGridLines:b] [showRowColHeaders:b] [showZeros:b] [rightToLeft:b] [tabSelected:b] [showRuler:b] [showOutlineSymbols:b] [defaultGridColor:b] [showWhiteSpace:b] [view:pageLayout] [topLeftCell:A2] [colorId:n] [zoomScale:n] [zoomScaleNormal:n] [zoomScaleSheetLayoutView:n] [zoomScalePageLayoutView:n]><pane [xSplit:n] [ySplit:n] [topLeftCell:B2] [activePane:bottomRight] [state:split]/><selection [pane:bottomRight] [activeCell:B2] [activeCellId:n] [sqref:B2]/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15" [baseColWidth:n] [defaultColWidth:9.5] [customHeight:b] [zeroHeight:b] [thickTop:b] [thickBottom:b] [outlineLevelRow:n] [outlineLevelCol:n]/>
<cols><col min="5" max="6" [width:12.5] [style:1] [hidden:b] [bestFit:b] [customWidth:b] [phonetic:b] [outlineLevel:n] [collapsed:b]/></cols>
<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row><row r="3" [spans:1:2] [s:1] [customFormat:b] [ht:20.5] [hidden:b] [customHeight:b] [outlineLevel:n] [collapsed:b] [thickTop:b] [thickBot:b] [ph:b]><c r="A3" s="1" [ph:b]><v>3</v></c></row></sheetData>
<sheetCalcPr [fullCalcOnLoad:b]/>
<sheetProtection [password:CC1A] [algorithmName:SHA-512] [hashValue:AAAA] [saltValue:BBBB] [spinCount:n] [sheet:b] [objects:b] [scenarios:b] [formatCells:b] [formatColumns:b] [formatRows:b] [insertColumns:b] [insertRows:b] [insertHyperlinks:b] [deleteColumns:b] [deleteRows:b] [selectLockedCells:b] [sort:b] [autoFilter:b] [pivotTables:b] [selectUnlockedCells:b]/>
<protectedRanges><protectedRange sqref="A9:B9" name="open" [password:CC1A] [algorithmName:SHA-512] [hashValue:AAAA] [saltValue:BBBB] [spinCount:n] [securityDescriptor:O]/></protectedRanges>
<scenarios [current:0] [show:0] [sqref:A9]><scenario name="one" count="1" [locked:b] [hidden:b] [user:someone] [comment:said]><inputCells r="A9" val="5" [deleted:b] [undone:b] [numFmtId:n]/></scenario></scenarios>
<autoFilter ref="G1:J9"><filterColumn colId="0" [hiddenButton:b] [showButton:b]><filters [blank:b] [calendarType:gregorian]><filter val="x"/></filters></filterColumn><filterColumn colId="1"><customFilters [and:b]><customFilter [operator:greaterThan] val="0"/></customFilters></filterColumn><filterColumn colId="2"><top10 val="10" [top:b] [percent:b] [filterVal:n]/></filterColumn><filterColumn colId="3"><colorFilter [dxfId:0] [cellColor:b]/></filterColumn></autoFilter>
<dataConsolidate [function:max] [leftLabels:b] [startLabels:b] [topLabels:b] [link:b]><dataRefs count="1"><dataRef ref="A1:B2" sheet="S"/></dataRefs></dataConsolidate>
<customSheetViews><customSheetView guid="{37E998C4-C9E5-D4B9-71C8-EB1FF731991C}" [scale:n] [colorId:n] [showPageBreaks:b] [showFormulas:b] [showGridLines:b] [showRowCol:b] [outlineSymbols:b] [zeroValues:b] [fitToPage:b] [printArea:b] [filter:b] [showAutoFilter:b] [hiddenRows:b] [hiddenColumns:b] [state:hidden] [filterUnique:b] [view:pageLayout] [showRuler:b] [topLeftCell:B2]/></customSheetViews><phoneticPr fontId="0" [type:Hiragana] [alignment:center]/>
<conditionalFormatting sqref="A9:A20" [pivot:b]><cfRule type="aboveAverage" priority="9" [dxfId:0] [stopIfTrue:b] [aboveAverage:b] [percent:b] [bottom:b] [equalAverage:b] [stdDev:n]/><cfRule type="top10" priority="8" [dxfId:0] [percent:b] [bottom:b] rank="3"/><cfRule type="iconSet" priority="7"><iconSet [iconSet:3Arrows] [showValue:b] [percent:b] [reverse:b]><cfvo type="percent" val="0" [gte:b]/><cfvo type="percent" val="33" [gte:b]/><cfvo type="percent" val="67" [gte:b]/></iconSet></cfRule><cfRule type="dataBar" priority="6"><dataBar [minLength:n] [maxLength:n] [showValue:b]><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>
<dataValidations count="1" [disablePrompts:b] [xWindow:n] [yWindow:n]><dataValidation sqref="B9:B20" [type:whole] [errorStyle:warning] [imeMode:off] [operator:greaterThan] [allowBlank:b] [showDropDown:b] [showInputMessage:b] [showErrorMessage:b] [errorTitle:t] [error:e] [promptTitle:p] [prompt:q]><formula1>1</formula1></dataValidation></dataValidations>
<hyperlinks><hyperlink ref="B1" location="S!A1" [tooltip:tip] [display:shown]/></hyperlinks>
<printOptions [horizontalCentered:b] [verticalCentered:b] [headings:b] [gridLines:b] [gridLinesSet:b]/>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup [paperSize:n] [paperHeight:297mm] [paperWidth:210mm] [scale:n] [firstPageNumber:n] [fitToWidth:n] [fitToHeight:n] [pageOrder:overThenDown] [orientation:landscape] [usePrinterDefaults:b] [blackAndWhite:b] [draft:b] [cellComments:atEnd] [useFirstPageNumber:b] [errors:blank] [horizontalDpi:n] [verticalDpi:n] [copies:n]/>
<headerFooter [differentOddEven:b] [differentFirst:b] [scaleWithDoc:b] [alignWithMargins:b]><oddHeader>&amp;Lhead</oddHeader></headerFooter>
<rowBreaks count="1" manualBreakCount="1"><brk id="30" [min:n] [max:n] [man:b] [pt:b]/></rowBreaks>
<colBreaks count="1" manualBreakCount="1"><brk id="12" [min:n] [max:n] [man:b] [pt:b]/></colBreaks>
<cellWatches><cellWatch r="A1"/></cellWatches>
<ignoredErrors><ignoredError sqref="A1:A3" [evalError:b] [twoDigitTextYear:b] [numberStoredAsText:b] [formula:b] [formulaRange:b] [unlockedFormula:b] [emptyCellReference:b] [listDataValidation:b] [calculatedColumn:b]/></ignoredErrors>
</worksheet>`,
	"xl/styles.xml": `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b [val:b]/><i [val:b]/><strike [val:b]/><condense [val:b]/><extend [val:b]/><outline [val:b]/><shadow [val:b]/><u [val:double]/><vertAlign val="superscript"/><sz val="12"/><color [auto:b] [indexed:n] [tint:0.5]/><name val="Arial"/><family val="2"/><charset val="1"/><scheme val="minor"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill [patternType:solid]><fgColor [indexed:n] [tint:0.5]/><bgColor [indexed:n]/></patternFill></fill><fill><gradientFill [type:path] [degree:n] [left:0.5] [right:0.5] [top:0.5] [bottom:0.5]><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF00FF00"/></stop></gradientFill></fill></fills>
<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border [diagonalUp:b] [diagonalDown:b] [outline:b]><left [style:thin]><color [indexed:n]/></left><right/><top/><bottom/><diagonal [style:thin]/></border><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" [applyNumberFormat:b] [applyFont:b] [applyFill:b] [applyBorder:b] [applyAlignment:b] [applyProtection:b]/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" [quotePrefix:b] [pivotButton:b] [applyNumberFormat:b] [applyFont:b] [applyFill:b] [applyBorder:b] [applyAlignment:b] [applyProtection:b]><alignment [horizontal:center] [vertical:top] [textRotation:n] [wrapText:b] [indent:n] [relativeIndent:n] [justifyLastLine:b] [shrinkToFit:b] [readingOrder:n]/><protection [locked:b] [hidden:b]/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0" [iLevel:n] [hidden:b] [customBuiltin:b]/></cellStyles>
<dxfs count="1"><dxf><font><b [val:b]/><i [val:b]/><strike [val:b]/></font><alignment [horizontal:center] [wrapText:b]/><border [diagonalUp:b] [diagonalDown:b] [outline:b]><left [style:thin]/></border><protection [locked:b] [hidden:b]/></dxf></dxfs>
<tableStyles count="1" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"><tableStyle name="Own" [pivot:b] [table:b] count="1"><tableStyleElement type="wholeTable" [size:n] [dxfId:0]/></tableStyle></tableStyles>
</styleSheet>`,
}

// spelledOut writes the settings out: "left out", or each with a value, those of yes or no all
// with that one.
func spelledOut(part, how string) string {
	n := 0
	return regexp.MustCompile(` \[(\w+):([^\]]+)\]`).ReplaceAllStringFunc(part, func(m string) string {
		if how == "left out" {
			return ""
		}
		name, kind, _ := strings.Cut(m[2:len(m)-1], ":")
		switch kind {
		case "b":
			kind = how
		case "n":
			if n++; how == "0" {
				kind = strconv.Itoa(n%7 + 1)
				if name == "textRotation" || name == "indexed" || name == "outlineLevel" || strings.HasSuffix(name, "Dpi") || strings.HasPrefix(name, "fitTo") {
					kind = "0"
				}
			} else {
				kind = strconv.Itoa(n%7 + 1)
			}
		}
		return " " + name + `="` + kind + `"`
	})
}

// settingsBook is the workbook with its settings so; without cells, too, where how says empty.
func settingsBook(t *testing.T, how string) []byte {
	t.Helper()
	how, empty := strings.CutPrefix(how, "empty ")
	how, prefixed := strings.CutPrefix(how, "prefixed ")
	var out bytes.Buffer
	z := zip.NewWriter(&out)
	put := func(name, text string) {
		w, err := z.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write([]byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" + text)); err != nil {
			t.Fatal(err)
		}
	}
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
	put("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`)
	put("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="`+rel+`officeDocument" Target="xl/workbook.xml"/></Relationships>`)
	put("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="`+rel+`worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="`+rel+`styles" Target="styles.xml"/></Relationships>`)
	for name, text := range settings {
		text = strings.ReplaceAll(spelledOut(text, how), "\n", "")
		if empty {
			text = rowsOf.ReplaceAllString(text, "<sheetData/>")
		}
		if prefixed {
			text = strings.Replace(plainTag.ReplaceAllString(text, "<${1}x:$2$3"), ` xmlns="`, ` xmlns:x="`, 1)
		}
		put(name, text)
	}
	if err := z.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// plainTag is a tag without a prefix, which other programs than Excel write with one.
var plainTag = regexp.MustCompile(`<(/?)(\w+)([\s/>])`)

var rowsOf = regexp.MustCompile(`<sheetData>.*</sheetData>`)

// settingOf is one element of a part, with where it stands.
type settingOf struct {
	path  string
	attrs map[string]string
}

func settingsOf(t *testing.T, data []byte, part string) (out []settingOf) {
	t.Helper()
	p, _, err := openPkg(data)
	if err != nil {
		t.Fatal(err)
	}
	b, err := p.read(part)
	if err != nil {
		t.Fatal(err)
	}
	d := xml.NewDecoder(bytes.NewReader(b))
	var at []string
	for {
		tok, err := d.Token()
		if err != nil {
			return out
		}
		switch tok := tok.(type) {
		case xml.StartElement:
			at = append(at, tok.Name.Local)
			s := settingOf{path: strings.Join(at, "/"), attrs: map[string]string{}}
			for _, a := range tok.Attr {
				if a.Name.Space == "xmlns" || a.Name.Local == "xmlns" {
					continue
				}
				v := a.Value
				switch v {
				case "true":
					v = "1"
				case "false":
					v = "0"
				}
				s.attrs[a.Name.Local] = v
			}
			out = append(out, s)
		case xml.EndElement:
			at = at[:len(at)-1]
		}
	}
}

// settingsEditor is what the edits here need of an editor, the full one or the one that
// streams while it can.
type settingsEditor interface {
	fixEditor
	InsertRows(sheet string, at, n int) error
	InsertCols(sheet string, at, n int) error
	RenameSheet(from, to string) error
	CopySheet(from, to string) ([]string, error)
	AddSheet(name, before, after string) error
	Style(sheet string, r grid.Range, l *Look) (StyleResult, error)
	SetNote(sheet string, row, col int, text, author string) error
	SortRange(sheet string, r grid.Range, keys []SortKey) (SortResult, error)
	View(sheet string, o ViewOptions) error
}

var settingsEdits = []struct {
	name string
	run  func(e settingsEditor) error
	// changes are the elements, by the end of their path, that the edit is about.
	changes string
	sheet   string // where S's settings stand after ("": S)
}{
	{name: "a value", run: func(e settingsEditor) error {
		return e.Set("S", 1, 1, input.Value{Kind: grid.Number, Num: 7})
	}},
	{name: "bold", run: func(e settingsEditor) error {
		yes := true
		_, err := e.Style("S", grid.Range{R1: 1, C1: 1, R2: 1, C2: 2}, &Look{Bold: &yes})
		return err
	}, changes: "row row/c"},
	{name: "a width", run: func(e settingsEditor) error {
		_, err := e.Style("S", grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}, &Look{Width: 30})
		return err
	}, changes: "cols/col"},
	{name: "a note", run: func(e settingsEditor) error { return e.SetNote("S", 1, 1, "look", "someone") }},
	{name: "rows", run: func(e settingsEditor) error { return e.InsertRows("S", 2, 1) }, changes: "row row/c"},
	{name: "columns", run: func(e settingsEditor) error { return e.InsertCols("S", 4, 1) }, changes: "cols/col"},
	{name: "renamed", run: func(e settingsEditor) error { return e.RenameSheet("S", "T") }, sheet: "T"},
	{name: "beside", run: func(e settingsEditor) error { return e.AddSheet("T", "", "") }},
	{name: "copied", run: func(e settingsEditor) error { _, err := e.CopySheet("S", "T"); return err }},
	{name: "the copy", run: func(e settingsEditor) error { _, err := e.CopySheet("S", "T"); return err }, sheet: "T"},
	{name: "a zoom", run: func(e settingsEditor) error { zoom := 80; return e.View("S", ViewOptions{Zoom: &zoom}) }, changes: "sheetView"},
}

// TestSettingsComeBack has every setting of a workbook in three ways: left out, no and yes.
func TestSettingsComeBack(t *testing.T) {
	for _, how := range []string{"left out", "0", "1", "empty 0", "prefixed 0", "prefixed 1"} {
		data := settingsBook(t, how)
		for _, edit := range settingsEdits {
			if strings.HasPrefix(how, "empty") && strings.Contains(edit.changes, "/col") {
				continue
			}
			for _, full := range []bool{false, true} {
				name := fmt.Sprintf("%s, %s, full %v", how, edit.name, full)
				file := filepath.Join(t.TempDir(), "book.xlsx")
				if err := os.WriteFile(file, data, 0o600); err != nil {
					t.Fatal(err)
				}
				var e settingsEditor
				var err error
				if full {
					e, err = OpenEditorData(file, data)
				} else {
					e, err = OpenAuto(file, data)
				}
				if err != nil {
					t.Fatal(name, err)
				}
				if err := edit.run(e); err != nil {
					t.Fatal(name, err)
				}
				after, err := e.Render()
				if err != nil {
					t.Fatal(name, err)
				}
				e.Close()
				if d := os.Getenv("DUMP"); d != "" { // to look at
					_ = os.WriteFile(filepath.Join(d, strings.ReplaceAll(name, " ", "_")+".xlsx"), after, 0o600)
				}
				_, parts, err := openPkg(after)
				if err != nil {
					t.Fatal(name, err)
				}
				for part := range settings {
					now := part
					if strings.Contains(part, "/worksheets/") {
						now = parts["S"]
						if edit.sheet != "" {
							now = parts[edit.sheet]
						}
					}
					compareSettings(t, name+" "+part, edit.changes, settingsOf(t, data, part), settingsOf(t, after, now))
				}
			}
		}
	}
}

// writes are what every edit does to a workbook: it has Excel calculate it, its size is told,
// and its looks and names are counted and led.
var writes = strings.Fields(`calcPr.fullCalcOnLoad dimension.ref styleSheet.Ignorable styleSheet.uid cellXfs.count fonts.count fills.count borders.count
	cellStyleXfs.count dxfs.count workbookPr.codeName rowBreaks.manualBreakCount colBreaks.manualBreakCount`)

// leads say which cells an element is about, and which other element.
var leads = strings.Fields(`ref sqref r id min max spans name s styleId colId location sheet`)

func compareSettings(t *testing.T, name, changes string, was, now []settingOf) {
	t.Helper()
	next := map[string][]settingOf{}
	for _, s := range now {
		next[s.path] = append(next[s.path], s)
	}
	for _, s := range was {
		if slices.ContainsFunc(strings.Fields(changes), func(c string) bool { return strings.HasSuffix(s.path, "/"+c) }) {
			continue
		}
		last := s.path[strings.LastIndex(s.path, "/")+1:]
		if len(next[s.path]) == 0 {
			if last == "pageSetup" && len(s.attrs) == 0 {
				continue // it says nothing
			}
			t.Errorf("%s: %s is gone", name, s.path)
			continue
		}
		n := next[s.path][0]
		next[s.path] = next[s.path][1:]
		free := func(a string) bool { return slices.Contains(writes, last+"."+a) || slices.Contains(leads, a) }
		for a, v := range s.attrs {
			if last == "sheetPr" && a == "codeName" && strings.Contains(name, "the copy") {
				if _, exists := n.attrs[a]; exists {
					t.Errorf("%s: the copy kept a VBA code name", name)
				}
				continue
			}
			if got, ok := n.attrs[a]; !ok && !(nothing(v) && noIfLeftOut(last)) && !(a == "tabSelected" && strings.Contains(name, "the copy")) {
				t.Errorf("%s: %s lost %s=%q", name, s.path, a, v)
			} else if ok && got != v && !free(a) {
				t.Errorf("%s: %s has %s=%q, not %q", name, s.path, a, got, v)
			}
		}
		for a, v := range n.attrs {
			if _, ok := s.attrs[a]; ok || free(a) || nothing(v) && noIfLeftOut(last) || a == "val" && v == "1" && len(n.attrs) == 1 { // <b/> is <b val="1"/>
				continue
			}
			t.Errorf("%s: %s got %s=%q", name, s.path, a, v)
		}
	}
}

// noIfLeftOut tells of the elements all whose settings are no, or none, when left out: to say
// so or not is one.
func noIfLeftOut(element string) bool {
	switch element {
	case "row", "c", "col", "brk", "alignment", "dataValidation":
		return true
	}
	return false
}

// What a protected sheet locks is counted, so that a file that locks less is found out.
func TestLocksAreCounted(t *testing.T) {
	count := func(tag string) map[string]int {
		out := map[string]int{}
		countRest([]byte(`<worksheet>`+tag+`</worksheet>`), out)
		return out
	}
	locks := func(m map[string]int) (n int) {
		for k, v := range m {
			if strings.HasPrefix(k, "locks on ") {
				n += v
			}
		}
		return n
	}
	short := count(`<sheetProtection password="CC1A" sheet="1" objects="1" scenarios="1"/>`)
	if locks(short) != 13 || short["protection passwords"] != 1 {
		t.Errorf("a sheet locked in few words: %v", short)
	}
	open := count(`<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0" sort="false" selectLockedCells="1"/>`)
	if locks(open) != 12 || open["protection passwords"] != 0 {
		t.Errorf("one open for formats and sorting: %v", open)
	}
	if none := count(`<sheetProtection/>`); locks(none) != 0 {
		t.Errorf("one not protected: %v", none)
	}
	// Each is told by its name, whatever else is locked now.
	same := func(sheet string) (string, bool) { return sheet, true }
	told := func(was, now map[string]int) (out []string) {
		for _, f := range FewerThan(map[string]map[string]int{"S": was}, map[string]map[string]int{"S": now}, same) {
			out = append(out, fmt.Sprintf("%s %d %d", f.What, f.Before, f.After))
		}
		return out
	}
	if got := told(short, open); !slices.Equal(got, []string{"locks on formatting cells 1 0", "locks on sorting 1 0", "protection passwords 1 0"}) {
		t.Errorf("opened: %q", got)
	}
	book := func(tag string) map[string]int {
		out := map[string]int{}
		countRest([]byte(`<workbook>`+tag+`</workbook>`), out)
		return out
	}
	if got := told(book(`<workbookProtection lockStructure="1" lockWindows="1"/>`), book(`<workbookProtection lockWindows="1" lockRevision="1"/>`)); !slices.Equal(got, []string{"locks on the workbook's sheets 1 0"}) {
		t.Errorf("the workbook opened: %q", got)
	}
	// The cells: three locked ones and a hidden formula.
	const styles = `<styleSheet><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="0"><protection locked="0"/></xf><xf numFmtId="0"><alignment wrapText="1"/><protection hidden="1"/></xf><xf numFmtId="0"/></cellXfs></styleSheet>`
	cells := func(rows string) map[string]int {
		out := count(`<sheetProtection sheet="1"/>`)
		countLocked([]byte(`<sheetData><row r="1">`+rows+`</row></sheetData>`), []byte(styles), out)
		return out
	}
	was := cells(`<c r="A1"><v>1</v></c><c r="B1" s="3"><v>1</v></c><c r="C1" s="1"/><c r="D1" s="2"><f>A1</f><v>1</v></c>`)
	for rows, want := range map[string][]string{
		`<c r="A1" s="1"><v>1</v></c><c r="B1" s="1"><v>1</v></c><c r="C1" s="1"/><c r="D1" s="2"><f>A1</f><v>1</v></c>`: {"locked cells 3 1"},
		`<c r="A1"><v>1</v></c><c r="B1" s="3"><v>1</v></c><c r="D1" s="0"><f>A1</f><v>1</v></c>`:                        {"hidden formulas of protected cells 1 0"},
		`<c r="A1"><v>1</v></c>`: nil, // a column went
		`<c r="A1"><v>1</v></c><c r="B1" s="3"><v>1</v></c><c r="C1" s="1"><v>5</v></c><c r="D1" s="2"><f>A1</f><v>1</v></c>`: nil, // one that was open, typed in
	} {
		if got := told(was, cells(rows)); !slices.Equal(got, want) {
			t.Errorf("%s: %q, want %q", rows, got, want)
		}
	}
	if got := told(was, map[string]int{}); !slices.Contains(got, "sheet protection 1 0") || slices.Contains(got, "locked cells 3 0") {
		t.Errorf("no protection: %q", got)
	}
}

func TestSheetFontDescent(t *testing.T) {
	const ns = ` xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"`
	const metric = ` x14ac:dyDescent="0.25"`
	head := func(binding, attr string) []byte {
		return []byte(`<worksheet` + binding + `><sheetFormatPr defaultRowHeight="15"` + attr + `/></worksheet>`)
	}
	for _, binding := range []string{ns, "", ` xmlns:x14ac="other"`} {
		got := settingsBack(head(ns, metric), head(binding, ""), sheetSettings, anyOf, anyOf)
		want := head(binding, "")
		if binding == ns {
			want = head(binding, metric)
		}
		if !bytes.Equal(got, want) {
			t.Errorf("got %s, want %s", got, want)
		}
	}
}
