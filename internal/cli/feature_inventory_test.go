package cli

import (
	"bytes"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"maps"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

const (
	invSheet  = "xl/worksheets/sheet1.xml"
	invDraw   = "xl/drawings/drawing1.xml"
	invVML    = "xl/drawings/vmlDrawing1.vml"
	invThread = "xl/threadedComments/threadedComment1.xml"
	invVBA    = "xl/vbaProject.bin"
)

// Keep the tables and headings sightForms needs. Add two pictures of each
// kind, with different bytes but the same description: counting the pictures
// or checking their labels can't catch a swap. The VBA part is inert text.
func inventoryBook(t *testing.T) []byte {
	t.Helper()
	check := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	pics, _ := partsOf(t, mustRead(t, pictureBook))
	f, err := excelize.OpenReader(bytes.NewReader(sightBook(t, "")))
	check(err)
	defer f.Close()
	for i := 1; i <= 2; i++ {
		img := pics[fmt.Sprintf("xl/media/image%d.png", i)]
		check(f.AddPictureFromBytes("Data", fmt.Sprintf("G%d", i+1), &excelize.Picture{
			Extension: ".png", File: []byte(img), Format: &excelize.GraphicOptions{AltText: "Sample"},
		}))
	}
	check(f.AddShape("Data", &excelize.Shape{Cell: "H2", Type: "rect", Width: 20, Height: 8,
		Paragraph: []excelize.RichTextRun{{Text: "Caption"}}}))
	check(f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"J7"}, Range: []string{"Data!B7:C7"}}))
	check(f.MergeCell("Data", "K3", "L3"))
	check(f.SetCellFormula("Data", "E9", "2+3")) // give check --fix a result to store
	buf, err := f.WriteToBuffer()
	check(err)
	p, order := partsOf(t, buf.Bytes())
	const types, rels, sheetRels = "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/worksheets/_rels/sheet1.xml.rels"
	add := func(part, text string) {
		if p[part] == "" {
			order = append(order, part)
			p[part] = text
			return
		}
		end := strings.LastIndex(p[part], "</")
		p[part] = p[part][:end] + text + p[part][end:]
	}
	// Transplant XlsxWriter's rich values and a thread with a reply.
	threads, _ := partsOf(t, mustRead(t, "../xlsx/testdata/threads.xlsx"))
	for _, part := range []string{invThread, "xl/persons/person.xml"} {
		add(part, strings.ReplaceAll(threads[part], "B3", "I3"))
	}
	add(sheetRels, regexp.MustCompile(`<Relationship Id="rIdThreads"[^>]+>`).FindString(threads[sheetRels]))
	add(rels, regexp.MustCompile(`<Relationship Id="rIdPersons"[^>]+>`).FindString(threads[rels]))
	add(types, strings.Join(regexp.MustCompile(`<Override PartName="/xl/(?:threadedComments|persons)/[^>]+>`).FindAllString(threads[types], -1), ""))
	for _, name := range slices.Sorted(maps.Keys(pics)) {
		if strings.HasPrefix(name, "xl/richData/") || name == "xl/metadata.xml" || strings.HasPrefix(name, "xl/media/") {
			data := pics[name]
			if strings.HasSuffix(name, ".rels") || strings.HasSuffix(name, ".xml") {
				data = strings.NewReplacer("media/image", "media/cell", "Blue", "Red").Replace(data)
			}
			add(strings.Replace(name, "media/image", "media/cell", 1), data)
		}
	}
	add(rels, strings.ReplaceAll(strings.Join(regexp.MustCompile(`<Relationship [^>]+Target="(?:metadata|richData)[^>]+>`).FindAllString(pics[rels], -1), ""), "rId", "rIdRich"))
	add(types, strings.Join(regexp.MustCompile(`<Override PartName="/xl/(?:metadata|richData)[^>]+>`).FindAllString(pics[types], -1), ""))
	add(invVBA, "inert placeholder")
	add(rels, `<Relationship Id="rIdProject" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`)
	add(types, `<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>`)
	p[types] = strings.Replace(p[types], "openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "ms-excel.sheet.macroEnabled.main+xml", 1)
	// As well as a form control, plant a boolean with a checkbox style.
	const bagNS = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"
	add("xl/featurePropertyBag/featurePropertyBag.xml", `<FeaturePropertyBags xmlns="`+bagNS+`"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>`)
	add(rels, `<Relationship Id="rIdBox" Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag" Target="featurePropertyBag/featurePropertyBag.xml"/>`)
	add(types, `<Override PartName="/xl/featurePropertyBag/featurePropertyBag.xml" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/>`)
	const xf = `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}"><xfpb:xfComplement xmlns:xfpb="` + bagNS + `" i="0"/></ext></extLst></xf>`
	p["xl/styles.xml"] = strings.NewReplacer(`<cellXfs count="2">`, `<cellXfs count="3">`, "</cellXfs>", xf+"</cellXfs>").Replace(p["xl/styles.xml"])
	for i, cell := range map[int]string{
		2: `<c r="F2" t="e" vm="1"><v>#VALUE!</v></c>`,
		3: `<c r="F3" t="e" vm="2"><v>#VALUE!</v></c>`,
		4: `<c r="G4" t="b" s="2"><v>1</v></c>`,
	} {
		row := fmt.Sprintf(`<row r="%d"`, i)
		start := strings.Index(p[invSheet], row)
		end := start + strings.Index(p[invSheet][start:], "</row>")
		p[invSheet] = p[invSheet][:end] + cell + p[invSheet][end:]
	}
	// One rule per location makes comparison unambiguous.
	p[invSheet] = regexp.MustCompile(`(?s)<conditionalFormatting .*?</conditionalFormatting>`).ReplaceAllString(p[invSheet],
		`<conditionalFormatting sqref="C3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>DATE(2026,3,1)</formula></cfRule></conditionalFormatting>`)
	p[invSheet] = strings.Replace(p[invSheet], `sqref="D2:D9"`, `sqref="D3"`, 1)
	p[invSheet] = strings.Replace(p[invSheet], `<hyperlink `, `<hyperlink tooltip="Details" `, 1)
	p[invDraw] = regexp.MustCompile(`<xdr:twoCellAnchor[^>]*>`).ReplaceAllString(p[invDraw], `<xdr:twoCellAnchor editAs="twoCell">`)
	p[invVML] = regexp.MustCompile(`(?s)<v:shape\b.*?</v:shape>`).ReplaceAllString(p[invVML],
		`<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;width:205pt;height:125pt;visibility:visible" fillcolor="#CCFFCC"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 2, 7, 5, 12, 9, 2</x:Anchor><x:Row>2</x:Row><x:Column>0</x:Column><x:Visible/></x:ClientData></v:shape>`)
	add(invVML, `<v:shapetype id="_x0000_t201" o:spt="201"/><v:shape id="_x0000_s1026" type="#_x0000_t201"><x:ClientData ObjectType="Checkbox"><x:Anchor>12, 1, 1, 2, 12, 12, 1, 6</x:Anchor><x:Checked>1</x:Checked></x:ClientData></v:shape>`)
	return zipOf(t, p, order)
}

// A reader just for this fixture. No Features, sheet model or comparison
// code: follow the package's actual relationships and read the XML by hand.
type invElement struct {
	XMLName  xml.Name
	Attrs    []xml.Attr   `xml:",any,attr"`
	Text     string       `xml:",chardata"`
	Children []invElement `xml:",any"`
}

func (n invElement) attr(name string) string {
	for _, a := range n.Attrs {
		if a.Name.Local == name {
			return a.Value
		}
	}
	return ""
}

func (n invElement) all(name string) (out []invElement) {
	for _, c := range n.Children {
		if c.XMLName.Local == name {
			out = append(out, c)
		} else {
			out = append(out, c.all(name)...)
		}
	}
	return out
}

func (n invElement) first(name string) invElement {
	if list := n.all(name); len(list) > 0 {
		return list[0]
	}
	return invElement{}
}

type inventory map[string]string // kind and location -> identity, contents and looks

func inventoryOf(t *testing.T, data []byte) inventory {
	t.Helper()
	p, _ := partsOf(t, data)
	read := func(part string) (n invElement) {
		if p[part] != "" {
			if err := xml.Unmarshal([]byte(p[part]), &n); err != nil {
				t.Fatalf("%s: %v", part, err)
			}
		}
		return
	}
	// Look up the target by relationship id (or type for implicit links).
	rels := func(part string) map[string]string {
		m := map[string]string{}
		dir := path.Dir(part)
		for _, r := range read(path.Join(dir, "_rels", path.Base(part)+".rels")).Children {
			to := r.attr("Target")
			if r.attr("TargetMode") != "External" {
				if !strings.HasPrefix(to, "/") {
					to = path.Join(dir, to)
				}
				to = strings.TrimPrefix(to, "/")
			}
			m[r.attr("Id")] = to
			m[path.Base(r.attr("Type"))] = to
		}
		return m
	}
	num := func(s string) int {
		i, err := strconv.Atoi(strings.TrimSpace(s))
		if err != nil {
			t.Fatalf("bad index %q", s)
		}
		return i
	}
	cell := func(row, col string) string { return grid.CellName(num(row)+1, num(col)+1) }
	out := inventory{}
	wb := rels("xl/workbook.xml")
	if vba := p[wb["vbaProject"]]; vba != "" {
		out["macro workbook"] = vba
	}
	var sheet string
	for _, s := range read("xl/workbook.xml").all("sheet") {
		if s.attr("name") == "Data" {
			sheet = wb[s.attr("id")]
		}
	}
	if sheet == "" {
		t.Fatal("Data is missing")
	}
	ws, links := read(sheet), rels(sheet)
	for _, a := range ws.all("mergeCell") {
		out["merged_cells Data!"+a.attr("ref")] = "merged"
	}
	for _, a := range ws.all("hyperlink") {
		out["link Data!"+a.attr("ref")] = links[a.attr("id")] + a.attr("location") + " " + a.attr("tooltip")
	}
	for _, a := range ws.all("dataValidation") {
		for _, at := range strings.Fields(a.attr("sqref")) {
			out["validation Data!"+at] = a.attr("type") + a.first("formula1").Text + a.attr("prompt") + a.attr("showDropDown")
		}
	}
	styles := read(wb["styles"])
	dxfs := styles.all("dxf")
	for _, a := range ws.all("conditionalFormatting") {
		r := a.first("cfRule")
		if r.attr("type") == "cellIs" {
			d := dxfs[num(r.attr("dxfId"))]
			out["conditional_format Data!"+a.attr("sqref")] = r.attr("operator") + r.first("formula").Text + d.first("b").attr("val") + d.first("color").attr("rgb")
		}
	}
	for _, g := range ws.all("sparklineGroup") {
		for _, a := range g.all("sparkline") {
			out["sparkline Data!"+a.first("sqref").Text] = a.first("f").Text + " " + g.attr("type") + g.first("colorSeries").attr("theme")
		}
	}
	// VML is separate from the note text: a note can survive and
	// still be the wrong size, colour or visibility.
	boxes := map[string]string{}
	for _, sh := range read(links[ws.first("legacyDrawing").attr("id")]).all("shape") {
		d := sh.first("ClientData")
		switch d.attr("ObjectType") {
		case "Checkbox":
			a := strings.Split(d.first("Anchor").Text, ",")
			out["control Data!"+cell(a[2], a[0])] = d.first("Checked").Text
		case "Note":
			at := cell(d.first("Row").Text, d.first("Column").Text)
			boxes[at] = sh.attr("fillcolor") + d.first("Visible").XMLName.Local
			for _, s := range strings.Split(sh.attr("style"), ";") {
				switch k, _, _ := strings.Cut(s, ":"); k {
				case "width", "height", "visibility":
					boxes[at] += s
				}
			}
		}
	}
	comments := read(links["comments"])
	for _, c := range comments.all("comment") {
		at := c.attr("ref")
		text := comments.all("author")[num(c.attr("authorId"))].Text
		for _, r := range c.all("t") {
			text += r.Text
		}
		out["note Data!"+at] = text + boxes[at]
	}
	for _, c := range read(links["threadedComment"]).all("threadedComment") {
		out["note Data!"+c.attr("ref")] += c.attr("personId") + c.first("text").Text
	}
	draw := links[ws.first("drawing").attr("id")]
	files := rels(draw)
	for _, a := range read(draw).all("twoCellAnchor") {
		from := a.first("from")
		at := cell(from.first("row").Text, from.first("col").Text)
		look := a.attr("editAs") + a.first("cNvPr").attr("descr") + a.first("ext").attr("cx")
		if id := a.first("blip").attr("embed"); id != "" {
			out["picture Data!"+at] = look + p[files[id]]
		} else if a.first("sp").XMLName.Local != "" {
			out["shape Data!"+at] = look + a.first("t").Text
		}
	}
	meta := read(wb["sheetMetadata"])
	values := meta.first("valueMetadata").all("rc")
	indices := meta.first("futureMetadata").all("rvb")
	rich := read(wb["rdRichValue"]).all("rv")
	images := read(wb["richValueRel"]).all("rel")
	files = rels(wb["richValueRel"])
	xfs := styles.first("cellXfs").Children
	box := read(wb["FeaturePropertyBag"]).first("bag").attr("type") == "Checkbox"
	for _, c := range ws.all("c") {
		if s := c.attr("s"); s != "" && box && xfs[num(s)].first("xfComplement").attr("i") == "0" {
			out["control Data!"+c.attr("r")] = "in-cell checkbox"
		}
		if vm := c.attr("vm"); vm != "" {
			rc := values[num(vm)-1]
			rv := rich[num(indices[num(rc.attr("v"))].attr("i"))].all("v")
			id := images[num(rv[0].Text)].attr("id")
			out["picture_in_cell Data!"+c.attr("r")] = rv[2].Text + p[files[id]]
		}
	}
	return out
}

// Where the original cells belong for these particular commands. No
// inference from what the editor did (the bug may be a wrong permutation).
const invSort = "sort B Data!A1:I9 Name"

func inventoryPosition(form, key, value string) (string, string) {
	if key == "macro workbook" {
		return key, value
	}
	kind, ref, _ := strings.Cut(key, " Data!")
	refs := strings.Split(ref, ":")
	for i, a := range refs {
		r, c, _ := grid.ParseCell(a)
		switch form {
		case invSort:
			// Name goes from n8 through n1. Rules stay on their cells.
			if c <= 9 && kind != "validation" && kind != "conditional_format" {
				r = 11 - r
			}
		case "rows insert B Data!2":
			r++
			value = strings.Replace(value, "Data!B7:C7", "Data!B8:C8", 1)
		case "rows delete B Data!4":
			if r > 4 {
				r--
				value = strings.Replace(value, "Data!B7:C7", "Data!B6:C6", 1)
			}
		case "cols insert B Data!A":
			c++
			value = strings.Replace(value, "Data!B7:C7", "Data!C7:D7", 1)
		case "cols delete B Data!A":
			if c > 1 {
				c--
				value = strings.Replace(value, "Data!B7:C7", "Data!A7:B7", 1)
			}
		case "cols delete B Data!I":
			if c > 9 {
				c--
			}
		case "cols delete B Data!E":
			if c > 5 {
				c--
			}
		case "move B Data!A2:H5 Data!A12":
			if c <= 8 {
				r += 10
			}
		}
		refs[i] = grid.CellName(r, c)
	}
	return kind + " Data!" + strings.Join(refs, ":"), value
}

func (before inventory) compare(t *testing.T, form string, after inventory, report *changeReport) {
	t.Helper()
	if report == nil || report.FeaturesUnchecked != "" || report.ValuesOnly {
		t.Fatalf("%s: no workbook comparison: %+v", form, report)
	}
	if len(report.FeaturesLostList) != report.FeaturesLost || len(report.FeaturesChangedList) != report.FeaturesChanged {
		t.Fatalf("%s: keep the cases smaller than the report's list limit: %+v", form, report)
	}
	// Other commands can remove a table or chart too. Compare only
	// the planted kinds, but include both false alarms and omissions.
	kinds := map[string]bool{}
	var want, got []string
	for key, v := range before {
		kind, _, _ := strings.Cut(key, " ")
		kinds[kind] = true
		where, value := inventoryPosition(form, key, v)
		if now, present := after[where]; !present {
			if where != key && after[key] == v {
				want = append(want, "changed "+key) // stayed when its record moved
			} else {
				want = append(want, "lost "+key)
			}
		} else if value != now {
			want = append(want, "changed "+where)
		}
	}
	for _, l := range report.FeaturesLostList {
		if kinds[l.Kind] {
			got = append(got, "lost "+l.Kind+" "+l.Where)
		}
	}
	for _, c := range report.FeaturesChangedList {
		if kinds[c.Kind] {
			got = append(got, "changed "+c.Kind+" "+c.Where)
			if c.Before == c.After {
				t.Errorf("%s: no difference described: %+v", form, c)
			}
		}
	}
	slices.Sort(want)
	slices.Sort(got)
	if !slices.Equal(want, got) {
		t.Errorf("%s: XML %q; report %q (%+v %+v)", form, want, got, report.FeaturesLostList, report.FeaturesChangedList)
	}
}

func TestEveryCommandFeatureInventory(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	t.Setenv("SHEETS_CACHE", "off")
	data := inventoryBook(t)
	base := inventoryOf(t, data)
	for _, key := range []string{
		"macro workbook", "note Data!A3", "note Data!I3", "link Data!A5", "conditional_format Data!C3", "validation Data!D3",
		"picture_in_cell Data!F2", "picture_in_cell Data!F3", "picture Data!G2", "picture Data!G3", "shape Data!H2",
		"sparkline Data!J7", "merged_cells Data!K3:L3", "control Data!M2", "control Data!G4",
	} {
		if base[key] == "" {
			t.Fatalf("%s missing: %v", key, slices.Sorted(maps.Keys(base)))
		}
	}
	// The full editor takes over a sort with notes, threads, links or
	// value metadata. Also run one without them and prove it streams.
	parts, order := partsOf(t, data)
	const rels = "xl/worksheets/_rels/sheet1.xml.rels"
	parts[rels] = regexp.MustCompile(`<Relationship [^>]+/(?:comments|threadedComment)"[^>]*>(?:</Relationship>)?`).ReplaceAllString(parts[rels], "")
	parts[invSheet] = regexp.MustCompile(`<hyperlinks>.*?</hyperlinks>`).ReplaceAllString(parts[invSheet], "")
	parts[invSheet] = regexp.MustCompile(`<c r="F[23]"[^>]+>.*?</c>`).ReplaceAllString(parts[invSheet], "")
	stream := zipOf(t, parts, order)
	e, err := xlsx.OpenAuto("", stream)
	if err != nil {
		t.Fatal(err)
	}
	defer e.Close()
	if _, err := e.SortRange("Data", grid.Range{R1: 2, C1: 1, R2: 9, C2: 9}, []xlsx.SortKey{{Col: 1}}); err != nil || !e.Streaming() {
		t.Fatalf("sort must exercise the streaming editor: %v", err)
	}
	forms := map[string]string{
		"sort":         invSort,
		"copy":         "copy B Data!A2:H5 Data!A12",
		"move":         "move B Data!A2:H5 Data!A12",
		"rows insert":  "rows insert B Data!2",
		"rows delete":  "rows delete B Data!4",
		"cols insert":  "cols insert B Data!A",
		"cols delete":  "cols delete B Data!E",
		"rows ungroup": "rows group B Data!2:6; rows ungroup B Data!2:6",
		"rows fold":    "rows group B Data!2:6; rows fold B Data!2:6",
		"rows unfold":  "rows group B Data!2:6 --fold; rows unfold B Data!2:6",
		"cols unfold":  "cols group B Data!B:C --fold; cols unfold B Data!B:C",
		"sheet delete": "sheet delete B Deals",
		"chart set":    "chart add B Data!A1:C9 --type bar --at P2; chart set B Data!P2 --title Units",
		"chart delete": "chart add B Data!A1:C9 --type bar --at P2; chart delete B Data!P2",
		"note":         "note B Data!A3 replacement",
		"link":         "link B Data!A5 https://example.org",
		"validate":     "validate B Data!D3 list x,y",
		"cond":         "cond B Data!C3 --clear",
		"clear":        "clear B Data!A2:F5 --all",
		"check":        "check B --fix --fail-on never",
		"convert":      "convert B out.csv --sheet Deals",
		"render":       "render B Data --format html",
		"agent-docs":   "agent-docs",
		"functions":    "functions",
		"undo":         "note B Data!A3 changed; undo B",
	}
	readOnly := strings.Fields("info peek read find lint diff render convert agent-docs functions")
	readOnly = append(readOnly, "chart list")
	var cases []string
	for _, c := range Commands() {
		form := forms[c.Name]
		if form == "" {
			form = sightExempt[c.Name][0]
			if list := sightForms[c.Name]; len(list) > 0 {
				form = list[0]
			}
		}
		if form == "" {
			t.Fatalf("add a feature inventory form for %s", c.Name)
		}
		cases = append(cases, form)
	}
	streamCase := len(cases)
	cases = append(cases, invSort, forms["undo"], "clear B Data!F2", "clear B Data!J7:L7 --all",
		"cols delete B Data!A", "cols delete B Data!I", "rows delete B Data!7",
		"clear B Data!G4", "clear B Data!G4 --all", "set B Data!G4 FALSE",
		"clear B Data!K3:L3 --format", "clear B Data!A3 --notes", "clear B Data!A5 --links",
		"validate B Data!D3 --clear", "set B Data!F2 other", "copy B Data!F2 Data!F3")
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for index, form := range cases {
			t.Run(mode+"/"+form, func(t *testing.T) {
				if form == forms["undo"] {
					t.Setenv("SHEETS_UNDO", "")
					t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
				}
				data, base := data, base
				if index == streamCase {
					data = stream
					base = inventoryOf(t, data)
				}
				file := filepath.Join(t.TempDir(), "book.xlsm")
				writeText(t, file, string(data))
				before := base
				for _, line := range strings.Split(form, "; ") {
					args, err := words.Texts(line)
					if err != nil {
						t.Fatal(err)
					}
					for i, a := range args {
						switch a {
						case "B":
							args[i] = file
						case "out.csv":
							args[i] = file + ".csv"
						}
					}
					reads := slices.ContainsFunc(readOnly, func(name string) bool { return line == name || strings.HasPrefix(line, name+" ") })
					if !reads {
						args = append(args, "--json")
					}
					var out, bad bytes.Buffer
					code := Main(args, strings.NewReader(sightInput[line]), &out, &bad)
					if code != 0 {
						t.Fatalf("%s exit %d: %.500s %.300s", line, code, out.String(), bad.String())
					}
					now := mustRead(t, file)
					if reads {
						if !bytes.Equal(now, data) {
							t.Fatalf("%s changed the file", line)
						}
						continue
					}
					var result struct {
						Change *changeReport `json:"change"`
					}
					if err := json.Unmarshal(out.Bytes(), &result); err != nil || result.Change == nil {
						t.Fatalf("%s: %v: %.500s", line, err, out.String())
					}
					after := inventoryOf(t, now)
					before.compare(t, line, after, result.Change)
					if line == forms["clear"] {
						for _, key := range []string{"note Data!A3", "link Data!A5", "conditional_format Data!C3", "picture_in_cell Data!F2", "picture_in_cell Data!F3"} {
							if _, kept := after[key]; kept {
								t.Errorf("clear --all did not remove %s", key)
							}
						}
						if after["validation Data!D3"] != base["validation Data!D3"] {
							t.Error("clear --all should keep the dropdown")
						}
					}
					before = after
				}
			})
		}
	}
}

// Damage an otherwise unchanged package. Require both the command's
// comparison and check --against to see the same individual changes as
// the independent reader. In particular, a count alone cannot catch swaps.
func TestFeatureInventoryDamage(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	data := inventoryBook(t)
	original, order := partsOf(t, data)
	before := inventoryOf(t, data)
	dir := t.TempDir()
	old, file := filepath.Join(dir, "old.xlsm"), filepath.Join(dir, "new.xlsm")
	writeText(t, old, string(data))
	for _, c := range []struct{ name, part, from, to string }{
		{"note colour", invVML, "#CCFFCC", "#00FF00"},
		{"note size", invVML, "width:205pt", "width:42pt"},
		{"note visibility", invVML, `<x:Visible/>`, ""},
		{"note box gone", invVML, `<v:shape id="_x0000_s1025".*?</v:shape>`, ""},
		{"thread reply", invThread, "Yes, checked", "No, uncertain"},
		{"thread gone", invThread, `<threadedComment .*?</threadedComment>`, ""},
		{"check box state", invVML, `<x:Checked>1`, `<x:Checked>0`},
		{"check box gone", invVML, `<v:shape id="_x0000_s1026".*?</v:shape>`, ""},
		{"cell checkbox gone", invSheet, `r="G4" t="b" s="2"`, `r="G4" t="b"`},
		{"text box", invDraw, "Caption", "Revised"},
		{"picture anchor mode", invDraw, `editAs="twoCell"`, `editAs="oneCell"`},
		{"drawings gone", invDraw, `<xdr:twoCellAnchor [^>]+>.*?</xdr:twoCellAnchor>`, ""},
		{"swap drawing images", "xl/media/image1.png", "", "xl/media/image2.png"},
		{"swap embedded images", "xl/media/cell1.png", "", "xl/media/cell2.png"},
		{"image description", "xl/richData/rdrichvalue.xml", ">Red<", ">Other<"},
		{"merge gone", invSheet, `<mergeCells .*?</mergeCells>`, ""},
		{"link tip", invSheet, "Details", "Costs"},
		{"dropdown", invSheet, `type="list"`, `type="list" showDropDown="1"`},
		{"format", "xl/styles.xml", `<b val="1"`, `<b val="0"`},
		{"sparkline colour", invSheet, `colorSeries theme="4"`, `colorSeries theme="5"`},
		{"macro changed", invVBA, "placeholder", "replacement"},
		{"macro disconnected", "xl/_rels/workbook.xml.rels", `<Relationship Id="rIdProject"[^>]+/>`, ""},
	} {
		t.Run(c.name, func(t *testing.T) {
			p := maps.Clone(original)
			if c.from == "" {
				p[c.part], p[c.to] = p[c.to], p[c.part]
			} else {
				p[c.part] = regexp.MustCompile(c.from).ReplaceAllString(p[c.part], c.to)
			}
			changed := zipOf(t, p, order)
			after := inventoryOf(t, changed)
			if maps.Equal(before, after) {
				t.Fatal("the test mutation made no observable change")
			}
			a := &app{}
			a.trackBytes(file, data, changed)
			before.compare(t, "edit", after, a.session.report())
			writeText(t, file, string(changed))
			r, _ := against(t, file, old)
			before.compare(t, "against", after, &changeReport{
				FeaturesLost: r.Summary.FeaturesLost, FeaturesLostList: r.FeaturesLost,
				FeaturesChanged: r.Summary.FeaturesChanged, FeaturesChangedList: r.FeaturesChanged,
			})
		})
	}
}

// XlsxWriter leaves the default yes off boolean font properties. An
// unrelated edit through the full editor writes it out again.
func TestFeatureInventoryRuleSpelling(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	t.Setenv("SHEETS_STREAM", "never")
	old := followBook(t, func(f *excelize.File) error {
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true, Italic: true, Strike: true}})
		if err != nil {
			return err
		}
		return f.SetConditionalFormat("Data", "C2:C10", []excelize.ConditionalFormatOptions{{Type: "cell", Criteria: ">", Value: "5", Format: &id}})
	})
	const styles = "xl/styles.xml"
	rewritePart(t, old, styles, func(b []byte) []byte {
		return regexp.MustCompile(`<dxf><font>.*?</font>`).ReplaceAll(b, []byte(`<dxf><font><strike/><i/><b/></font>`))
	})
	if !strings.Contains(followPart(t, old, styles), "<strike/><i/><b/>") {
		t.Fatal("missing differential font")
	}
	file := edited(t, old, filepath.Join(t.TempDir(), "copy.xlsx"))
	if out, code := runCLI("", "copy", file, "Data!B1", "Data!D1"); code != 0 || !strings.Contains(head(t, out), "0 features lost,") {
		t.Fatalf("copy: %s", out)
	}
	if !strings.Contains(followPart(t, file, styles), `<b val="1"`) {
		t.Fatal("copy did not exercise the font rewrite")
	}
	if r, _ := against(t, file, old); len(r.FeaturesLost)+len(r.FeaturesChanged) != 0 {
		t.Fatalf("against: lost %v, changed %v", r.FeaturesLost, r.FeaturesChanged)
	}
}

// A rule split over two ranges still covers the original cells. Another
// rule with the same formula elsewhere is neither a piece nor a substitute.
func TestFeatureInventoryRulePieces(t *testing.T) {
	rule := func(where, formula string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeatureCond, Sheet: "S", Type: "expression", Where: where, Rule: formula}
	}
	before := []xlsx.Feature{rule("C2:D2", "A2>0"), rule("C6:D6", "A6>0")}
	after := []xlsx.Feature{rule("C2", "A2>0"), rule("D2", "B2>0"), rule("C6", "A6>0")}
	lost, changed := compareFeatures(before, after, nil, nil, nil)
	if len(lost) != 0 || len(changed) != 1 || changed[0].Where != "S!C6" {
		t.Fatalf("only row 6 lost coverage: lost %v, changed %v", lost, changed)
	}

	// Two old rules coalesced into one with multiple areas. The second
	// location uses the common formula origin, not the start of that area.
	after = []xlsx.Feature{rule("C2:D2 C6:D6", "A2>0")}
	if lost := lostFeatures(before, after, nil, nil, nil); len(lost) != 0 {
		t.Fatalf("same formula at both locations: lost %v", lost)
	}
	before[1].Rule = "B6>0"
	if lost := lostFeatures(before, after, nil, nil, nil); len(lost) != 1 || lost[0].Where != "S!C6:D6" {
		t.Fatalf("wrong column at the second location: lost %v", lost)
	}
}

// A faulty sort left everything present, even the right image bytes,
// but over the wrong rows. Give the command's report the actual saved
// cells and the permutation, with the old drawing and thread spliced back.
func TestFeatureInventoryLeftBehind(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	data := inventoryBook(t)
	p, _ := partsOf(t, data)
	before := inventoryOf(t, data)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		file := filepath.Join(t.TempDir(), "sort.xlsm")
		writeText(t, file, string(data))
		if out, code := runCLI("", "sort", file, "Data!A1:I9", "Name"); code != 0 {
			t.Fatal(out)
		}
		parts, order := partsOf(t, mustRead(t, file))
		for _, name := range []string{invDraw, invThread} {
			if parts[name] == p[name] {
				t.Fatalf("%s did not move", name)
			}
			parts[name] = p[name]
		}
		changed := zipOf(t, parts, order)
		s := batchSession(file, data)
		s.after = changed
		s.went = []xlsx.Went{{LineOp: xlsx.LineOp{Sheet: "Data", Src: grid.Range{R1: 2, C1: 1, R2: 9, C2: 9}}, Sorted: true, Rows: []int{7, 6, 5, 4, 3, 2, 1, 0}}}
		after := inventoryOf(t, changed)
		before.compare(t, invSort, after, s.report())
	}
}
