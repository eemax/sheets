package cli

import (
	"archive/zip"
	"bytes"
	"fmt"
	"html"
	"io"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"
)

// rarePlace is a place Excel for Mac does not write, put in the workbook of
// TestFollowPlaces: text goes in before the first of `before` in part, or is
// a part of its own (before ""), and at finds what it says.
type rarePlace struct {
	key, home, value   string
	part, before, text string
	at                 string
}

const (
	x14Ns   = `xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"`
	msRel   = "http://schemas.microsoft.com/office/"
	openRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
)

var rarePlaces = []rarePlace{
	{"controlPr@linkedCell", "Data", "C5", "xl/worksheets/sheet1.xml", "</controls>",
		`<control shapeId="1031" name="ComboBox1"><controlPr defaultSize="0" autoLine="0" linkedCell="C5" listFillRange="Data!A6:A9"><anchor moveWithCells="1"><from><xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>17</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></controlPr></control>`,
		`ComboBox1"><controlPr[^>]*linkedCell="([^"]*)"`},
	{"controlPr@listFillRange", "Data", "Data!A6:A9", "", "", "", `listFillRange="([^"]*)"`},
	{"controlPr@linkedCell", "Other", "Data!C5", "xl/worksheets/sheet2.xml", "</controls>",
		`<control shapeId="2031" name="ListBox1"><controlPr defaultSize="0" linkedCell="Data!C5"/></control>`, `ListBox1"><controlPr[^>]*linkedCell="([^"]*)"`},
	{"formControlPr@fmlaRange", "Data", "$A$6:$A$9", "xl/ctrlProps/ctrlProp1.xml", ` fmlaLink=`, ` fmlaRange="$A$6:$A$9"`, `fmlaRange="([^"]*)"`},
	{"formControlPr@fmlaGroup", "Data", "$C$7", "xl/ctrlProps/ctrlProp1.xml", ` fmlaLink=`, ` fmlaGroup="$C$7"`, `fmlaGroup="([^"]*)"`},
	{"FmlaRange", "Data", "$A$6:$A$9", "xl/drawings/vmlDrawing1.vml", `<x:FmlaLink>`, `<x:FmlaRange>$A$6:$A$9</x:FmlaRange>`, `<x:FmlaRange>([^<]*)<`},
	{"FmlaGroup", "Data", "$C$7", "xl/drawings/vmlDrawing1.vml", `<x:FmlaLink>`, `<x:FmlaGroup>$C$7</x:FmlaGroup>`, `<x:FmlaGroup>([^<]*)<`},
	{"cellSmartTags@r", "Data", "B8", "xl/worksheets/sheet1.xml", "<drawing ", `<smartTags><cellSmartTags r="B8"><cellSmartTag type="0"/></cellSmartTags></smartTags>`, `<cellSmartTags r="([^"]*)"`},
	{"webPublishItem@sourceRef", "Data", "B5:D6", "xl/worksheets/sheet1.xml", "<extLst>",
		`<webPublishItems count="1"><webPublishItem id="1" divId="d" sourceType="range" sourceRef="B5:D6" destinationFile="p.htm"/></webPublishItems>`, `sourceRef="([^"]*)"`},
	{"scenarios@sqref", "Data", "G5", "xl/worksheets/sheet1.xml", ` current="0"`, ` sqref="G5"`, `<scenarios[^>]*sqref="([^"]*)"`},
	{"cfvo@val", "Data", "$B$7", "xl/worksheets/sheet1.xml", "<dataValidations ",
		`<conditionalFormatting sqref="S20"><cfRule type="colorScale" priority="9"><colorScale><cfvo type="min"/><cfvo type="formula" val="$B$7"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>`,
		`<cfvo type="formula" val="([^"]*)"`},
	{"webExtension", "Data", "Data!$C$6:$C$9", "xl/worksheets/sheet1.xml", "</extLst>",
		`<ext uri="{F7C9EE02-42E1-4005-9D12-6889AFFD525C}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:webExtensions xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x15:webExtension appRef="{11111111-2222-3333-4444-555555555555}"><xm:f>Data!$C$6:$C$9</xm:f></x15:webExtension></x15:webExtensions></ext>`,
		`<x15:webExtension [^>]*><xm:f>([^<]*)<`},
	{"sqref15", "Data", "Data!$B$2:$B$10", "xl/charts/chart1.xml", "</c:lineChart>",
		`<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:filteredLineSeries><c15:ser><c:idx val="1"/><c:order val="1"/><c:val><c:numRef><c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:formulaRef><c15:sqref>Data!$B$2:$B$10</c15:sqref></c15:formulaRef></c:ext></c:extLst></c:numRef></c:val></c15:ser></c15:filteredLineSeries></c:ext></c:extLst>`,
		`<c15:sqref>([^<]*)<`},
	{"cameraTool@cellRange", "Data", "Data!$B$5:$C$6", "xl/drawings/drawing1.xml", "</xdr:wsDr>",
		`<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>20</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>21</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>21</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="99" name="Camera"/><xdr:cNvPicPr><a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="Data!$B$5:$C$6" spid="_x0000_s1099"/></a:ext></a:extLst></xdr:cNvPicPr></xdr:nvPicPr><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`,
		`cellRange="([^"]*)"`},
	{"parameter@cell", "(workbook)", "Data!$C$5", "xl/connections.xml", "",
		`<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="q" type="1" refreshedVersion="6"><dbPr connection="DSN=x" command="select ?"/><parameters count="1"><parameter name="p" parameterType="cell" refreshOnChange="1" cell="Data!$C$5"/></parameters></connection></connections>`,
		`parameterType="cell"[^>]* cell="([^"]*)"`},
	{"singleXmlCell@r", "Data", "B8", "xl/tables/tableSingleCells1.xml", "",
		`<singleXmlCells xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><singleXmlCell id="9" r="B8" connectionId="0"><xmlCellPr id="1" uniqueName="u"><xmlPr mapId="1" xpath="/a/b" xmlDataType="string"/></xmlCellPr></singleXmlCell></singleXmlCells>`,
		`<singleXmlCell [^>]*\br="([^"]*)"`},
	{"nsvFilter@ref", "Data", "A5:D9", "xl/namedSheetViews/namedSheetView1.xml", "",
		`<namedSheetViews xmlns="http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews"><namedSheetView name="View1" id="{11111111-2222-3333-4444-555555555556}"><nsvFilter filterId="{11111111-2222-3333-4444-555555555557}" ref="A5:D9"><columnFilter colId="2" id="{11111111-2222-3333-4444-555555555559}"/><sortRules><sortRule colId="3" id="{11111111-2222-3333-4444-555555555560}"/></sortRules></nsvFilter></namedSheetView></namedSheetViews>`,
		`<nsvFilter [^>]*\bref="([^"]*)"`},
	{"rangeSet@ref", "P", "A5:D10", "xl/pivotCache/pivotCacheDefinition1.xml", `<worksheetSource `,
		`<consolidation autoPage="0"><rangeSets count="1"><rangeSet ref="A5:D10" sheet="Data"/></rangeSets></consolidation>`, `<rangeSet [^>]*\bref="([^"]*)"`},
}

// otherPlaces are more of them, not ones a name may stand in; at has a group
// for each number of a drawing's corners.
var otherPlaces = []rarePlace{
	{"anchor", "Data", "c16,r8,c17,r9", "", "", "", `ComboBox1">.*?<xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>.*?<xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>`},
	{"controlPr@macro", "Data", "Module1.C5", "xl/worksheets/sheet1.xml", ` linkedCell="C5" listFillRange`, ` macro="Module1.C5"`, `ComboBox1"><controlPr[^>]*macro="([^"]*)"`},
	{"objectPr@macro", "Data", "Module1.C5", "xl/worksheets/sheet1.xml", "<controls>",
		`<oleObjects><oleObject progId="Package" shapeId="1040"><objectPr defaultSize="0" macro="Module1.C5"/></oleObject></oleObjects>`, `<objectPr[^>]*macro="([^"]*)"`},
	{"formControlPr@fmlaTxbx", "Data", "$B$8", "xl/ctrlProps/ctrlProp1.xml", ` fmlaLink=`, ` fmlaTxbx="$B$8"`, `fmlaTxbx="([^"]*)"`},
	{"FmlaTxbx", "Data", "$B$8", "xl/drawings/vmlDrawing1.vml", `<x:FmlaLink>`, `<x:FmlaTxbx>$B$8</x:FmlaTxbx>`, `<x:FmlaTxbx>([^<]*)<`},
	{"FmlaPict", "Data", "$B$8:$C$9", "xl/drawings/vmlDrawing1.vml", `<x:FmlaLink>`, `<x:FmlaPict>$B$8:$C$9</x:FmlaPict>`, `<x:FmlaPict>([^<]*)<`},
	{"formula2", "Data", "$B$7", "xl/worksheets/sheet1.xml", "</dataValidations>",
		`<dataValidation type="whole" sqref="S21"><formula1>1</formula1><formula2>$B$7</formula2></dataValidation>`, `<formula2>([^<]*)<`},
	{"totalsRowFormula", "Led", "SUM(Data!$B$6:$B$9)", "xl/tables/table1.xml", "</tableColumn>", `<totalsRowFormula>SUM(Data!$B$6:$B$9)</totalsRowFormula>`, `<totalsRowFormula>([^<]*)<`},
	{"columnFilter@colId", "Data", "2", "", "", "", `<columnFilter [^>]*\bcolId="([^"]*)"`},
	{"sortRule@colId", "Data", "3", "", "", "", `<sortRule [^>]*\bcolId="([^"]*)"`},
	{"rangeSet@sheet", "P", "Data", "", "", "", `<rangeSet [^>]*\bsheet="([^"]*)"`},
	{"pivotSource", "Data", "[Book.xlsx]Data!PivotTable1", "xl/charts/chart1.xml", "<c:chart>", `<c:pivotSource><c:name>[Book.xlsx]Data!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource>`, `<c:pivotSource><c:name>([^<]*)<`},
	{"pivotArea@offset", "P", "B2:C3", "xl/pivotTables/pivotTable1.xml", "<pivotTableStyleInfo ", `<formats count="1"><format dxfId="0"><pivotArea outline="0" offset="B2:C3"/></format></formats>`, `<pivotArea [^>]*offset="([^"]*)"`},
	{"sheetPr@syncRef", "Data", "B7", "xl/worksheets/sheet1.xml", "<dimension ", `<sheetPr syncVertical="1" syncRef="B7"/>`, `<sheetPr [^>]*syncRef="([^"]*)"`},
	{"sheetView@topLeftCell", "Data", "A5", "xl/worksheets/sheet1.xml", ` workbookViewId="0">`, ` topLeftCell="A5"`, `<sheetView [^>]*topLeftCell="([^"]*)"`},
	{"selection@activeCell", "Data", "B8", "xl/worksheets/sheet1.xml", "</sheetView>", `<selection activeCell="B8" sqref="B8:C9"/>`, `<selection [^>]*activeCell="([^"]*)"`},
	{"selection@sqref", "Data", "B8:C9", "", "", "", `<selection [^>]*sqref="([^"]*)"`},
	{"customSheetView@topLeftCell", "Data", "A6", "xl/worksheets/sheet1.xml", "<mergeCells ",
		`<customSheetViews><customSheetView guid="{11111111-2222-3333-4444-555555555558}" topLeftCell="A6"/></customSheetViews>`, `<customSheetView [^>]*topLeftCell="([^"]*)"`},
	{"oleSize@ref", "(workbook)", "A5:D9", "xl/workbook.xml", "<extLst>", `<oleSize ref="A5:D9"/>`, `<oleSize ref="([^"]*)"`},
	{"tr@r", "Data", "C5", "xl/volatileDependencies.xml", "",
		`<volTypes xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><volType type="realTimeData"><main first="rtd"><tp t="s"><v>x</v><stp>a</stp><tr r="C5" s="1"/></tp></main></volType></volTypes>`, `<tr r="([^"]*)"`},
	{"cell@r", "(workbook)", "C5", "xl/externalLinks/externalLink1.xml", "",
		`<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook><sheetNames><sheetName val="Data"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="5"><cell r="C5"><v>1</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`, `<cell r="([^"]*)"`},
	{"raf@ref", "(workbook)", "A5:D9", "xl/revisions/revisionLog1.xml", "",
		`<revisions xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><raf ref="A5:D9"/><rcft sheetId="1"/><rfmt sheetId="1" sqref="C5"/><rm rId="1" sheetId="1" source="B5:B6" destination="B7:B8"/><rqt ref="C6"/><rrc rId="2" sId="1" ref="A5:A6" action="insertRow"><undo index="0" exp="ref" dr="$C$5" r="C7" sId="1"/></rrc><rcmt sheetId="1" cell="C9"/><rcc rId="3" sId="1"><oc r="B9"/><nc r="C8"/><oldFormula>Data!C5</oldFormula></rcc></revisions>`, `<raf ref="([^"]*)"`},
	{"rcft@sheetId", "(workbook)", "1", "", "", "", `<rcft sheetId="([^"]*)"`},
	{"rfmt@sqref", "(workbook)", "C5", "", "", "", `<rfmt [^>]*sqref="([^"]*)"`},
	{"rm@source", "(workbook)", "B5:B6", "", "", "", `<rm [^>]*source="([^"]*)"`},
	{"rm@destination", "(workbook)", "B7:B8", "", "", "", `<rm [^>]*destination="([^"]*)"`},
	{"rqt@ref", "(workbook)", "C6", "", "", "", `<rqt ref="([^"]*)"`},
	{"rrc@ref", "(workbook)", "A5:A6", "", "", "", `<rrc [^>]*ref="([^"]*)"`},
	{"undo@dr", "(workbook)", "$C$5", "", "", "", `<undo [^>]*dr="([^"]*)"`},
	{"undo@r", "(workbook)", "C7", "", "", "", `<undo [^>]* r="([^"]*)"`},
	{"rcmt@cell", "(workbook)", "C9", "", "", "", `<rcmt [^>]*cell="([^"]*)"`},
	{"oc@r", "(workbook)", "B9", "", "", "", `<oc r="([^"]*)"`},
	{"nc@r", "(workbook)", "C8", "", "", "", `<nc r="([^"]*)"`},
	{"oldFormula", "(workbook)", "Data!C5", "", "", "", `<oldFormula>([^<]*)<`},
}

// rareLinks are the relationships that lead to the parts put in.
var rareLinks = map[string]string{
	"xl/worksheets/_rels/sheet1.xml.rels": `<Relationship Id="rId71" Type="` + openRel + `tableSingleCells" Target="../tables/tableSingleCells1.xml"/><Relationship Id="rId72" Type="` + msRel + `2019/04/relationships/namedSheetView" Target="../namedSheetViews/namedSheetView1.xml"/>`,
	"xl/_rels/workbook.xml.rels": `<Relationship Id="rId71" Type="` + openRel + `connections" Target="connections.xml"/><Relationship Id="rId72" Type="` + openRel + `volatileDependencies" Target="volatileDependencies.xml"/>` +
		`<Relationship Id="rId73" Type="` + openRel + `externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId74" Type="` + openRel + `revisionLog" Target="revisions/revisionLog1.xml"/>`,
	"[Content_Types].xml": `<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>` +
		`<Override PartName="/xl/volatileDependencies.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml"/>` +
		`<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>` +
		`<Override PartName="/xl/revisions/revisionLog1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.revisionLog+xml"/>` +
		`<Override PartName="/xl/tables/tableSingleCells1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml"/>` +
		`<Override PartName="/xl/namedSheetViews/namedSheetView1.xml" ContentType="application/vnd.ms-excel.namedsheetviews+xml"/>`,
}

func rareBook(t *testing.T) []byte {
	t.Helper()
	parts, order := partsOf(t, placesBook(t))
	for name, links := range rareLinks {
		end := "</Relationships>"
		if name == "[Content_Types].xml" {
			end = "</Types>"
		}
		parts[name] = strings.Replace(parts[name], end, links+end, 1)
	}
	const view = ` workbookViewId="0"/>` // opened, for what goes in it
	parts["xl/worksheets/sheet1.xml"] = strings.Replace(parts["xl/worksheets/sheet1.xml"], view, strings.Replace(view, "/>", "></sheetView>", 1), 1)
	for _, p := range slices.Concat(rarePlaces, otherPlaces) {
		switch {
		case p.text == "":
		case p.before == "":
			parts[p.part] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + p.text
			order = append(order, p.part)
		case !strings.Contains(parts[p.part], p.before):
			t.Fatalf("%s: no %s in %s", p.key, p.before, p.part)
		default:
			parts[p.part] = strings.Replace(parts[p.part], p.before, p.text+p.before, 1)
		}
	}
	return zipOf(t, parts, order)
}

func zipOf(t *testing.T, parts map[string]string, order []string) []byte {
	t.Helper()
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, name := range order {
		x, err := w.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		io.WriteString(x, parts[name])
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

func partsOf(t *testing.T, data []byte) (parts map[string]string, order []string) {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	parts = map[string]string{}
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			t.Fatal(err)
		}
		parts[f.Name] = string(b)
		order = append(order, f.Name)
	}
	return parts, order
}

// reachable are the parts something leads to: excelize leaves some of a sheet
// deleted behind, which no program reads.
func reachable(parts map[string]string) map[string]bool {
	out := map[string]bool{}
	var walk func(part string)
	walk = func(part string) {
		if out[part] || parts[part] == "" {
			return
		}
		out[part] = true
		dir := path.Dir(part)
		for _, m := range regexp.MustCompile(` Target="([^"]*)"`).FindAllStringSubmatch(parts[path.Join(dir, "_rels", path.Base(part)+".rels")], -1) {
			to, whole := strings.CutPrefix(m[1], "/")
			if !whole {
				to = path.Join(dir, to)
			}
			walk(to)
		}
	}
	walk("xl/workbook.xml")
	return out
}

// The places few workbooks have do what the table says too, after the edits
// that move, rename or delete, in both editors.
func TestFollowRarePlaces(t *testing.T) {
	table := placeTable(t)
	data := rareBook(t)
	books := map[string][]byte{"never": data, "always": streamed(t, data)}
	t.Setenv("SHEETS_UNDO", "off")
	for _, e := range followEdits() {
		if e.text == nil {
			continue
		}
		for _, ed := range []string{"always", "never"} {
			t.Run(e.name+"/"+ed, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(books[ed]))
				cmd := slices.Clone(e.cmd)
				cmd[slices.Index(cmd, "BOOK")] = p
				if said, code := runCLI("", cmd...); code != 0 {
					t.Fatal(said)
				}
				if ed == "always" {
					didStream(t, e, mustRead(t, p))
				}
				parts, order := partsOf(t, mustRead(t, p))
				var all strings.Builder
				reached := reachable(parts)
				for _, name := range order {
					if reached[name] {
						all.WriteString(parts[name])
					}
				}
				for _, r := range slices.Concat(rarePlaces, otherPlaces) {
					row, ok := table[r.key]
					if !ok {
						t.Fatalf("%s is in no row of docs/what-follows.md", r.key)
					}
					want, there := e.want(table, cellPlace{home: r.home, key: r.key, value: r.value})
					got := regexp.MustCompile(r.at).FindStringSubmatch(all.String())
					if len(got) == 5 { // a drawing's corners
						got[1] = fmt.Sprintf("c%s,r%s,c%s,r%s", got[1], got[2], got[3], got[4])
					}
					switch {
					case !there && got != nil:
						t.Errorf("%s (%s): there is %q, its cells gone", r.key, row.becomes, got[1])
					case there && got == nil:
						t.Errorf("%s: missing, want %q", r.key, want.value)
					case there && html.UnescapeString(got[1]) != want.value:
						t.Errorf("%s: %q, want %q", r.key, html.UnescapeString(got[1]), want.value)
					}
				}
			})
		}
	}
}

// A name renamed is renamed wherever it is used, in both editors.
func TestFollowNameRenamed(t *testing.T) {
	parts, order := partsOf(t, rareBook(t))
	for _, p := range rarePlaces {
		if p.part == "" && p.key != "controlPr@listFillRange" {
			continue
		}
		by := "Nc"
		switch p.key {
		case "cellSmartTags@r", "webPublishItem@sourceRef", "scenarios@sqref", "singleXmlCell@r", "nsvFilter@ref":
			continue // cells only
		case "sqref15":
			by = "[0]!Nc"
		case "rangeSet@ref":
			parts[p.part] = strings.Replace(parts[p.part], `<rangeSet ref="A5:D10" sheet="Data"/>`, `<rangeSet name="Nc"/>`, 1)
			continue
		}
		part := p.part
		if part == "" {
			part = "xl/worksheets/sheet1.xml"
		}
		at := regexp.MustCompile(p.at).FindStringSubmatchIndex(parts[part])
		if at == nil {
			t.Fatalf("no %s", p.key)
		}
		parts[part] = parts[part][:at[2]] + by + parts[part][at[3]:]
	}
	sheet := parts["xl/worksheets/sheet1.xml"]
	sheet = strings.Replace(sheet, `<formula>C6&gt;$B$7</formula>`, `<formula>C6&gt;Nc</formula>`, 1)
	sheet = strings.Replace(sheet, `<xm:f>Data!B3:D3</xm:f>`, `<xm:f>Nc</xm:f>`, 1)
	sheet = regexp.MustCompile(`<dataRef [^>]*>`).ReplaceAllString(sheet, `<dataRef name="Nc"/>`)
	parts["xl/worksheets/sheet1.xml"] = strings.Replace(sheet, `<formula1>$A$6:$A$9</formula1>`, `<formula1>Nc</formula1>`, 1)
	parts["xl/drawings/drawing1.xml"] = strings.Replace(parts["xl/drawings/drawing1.xml"], `textlink="$C$5"`, `textlink="Nc"`, 1)
	named := regexp.MustCompile(`\bNc\b`)
	count := func(re *regexp.Regexp, parts map[string]string) (n int) {
		for name, s := range parts {
			if strings.HasPrefix(name, "xl/") {
				n += len(re.FindAllString(s, -1))
			}
		}
		return n
	}
	uses := count(named, parts)
	if uses < 18 {
		t.Fatalf("only %d uses of the name", uses)
	}
	t.Setenv("SHEETS_UNDO", "off")
	for _, ed := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", ed)
		p := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, p, string(zipOf(t, parts, order)))
		if said, code := runCLI("", "name", p, "--rename", "Nc", "Limit"); code != 0 {
			t.Fatal(said)
		}
		now, _ := partsOf(t, mustRead(t, p))
		for name, s := range now {
			if strings.HasPrefix(name, "docProps/") {
				continue // a list for people, which Excel makes again
			}
			for _, at := range named.FindAllStringIndex(s, -1) {
				t.Errorf("%s: %s still says …%s…", ed, name, s[max(0, at[0]-40):min(len(s), at[1]+10)])
			}
		}
		if n := count(regexp.MustCompile(`\bLimit\b`), now); n != uses {
			t.Errorf("%s: %d uses of it, and %d now", ed, uses, n)
		}
	}
}
