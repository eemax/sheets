package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"path"
	"reflect"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The errors newer than the file format (#SPILL!, #CALC!) are stored as
// #VALUE!, for readers older than they are, with the error itself in the
// cell's value metadata: vm counts into xl/metadata.xml, which points at a
// rich value whose errorType says which error it is.

// errorTypes are the errorTypes desktop Excel was seen to show each error
// for (2026-12-22). It shows 14 as #CALC! and 18 as #UNKNOWN!, which others
// are: those are read as the #VALUE! they are stored as.
var errorTypes = map[string]int{"#SPILL!": 8, "#CONNECT!": 9, "#BLOCKED!": 10, "#UNKNOWN!": 11, "#FIELD!": 12, "#CALC!": 13, "#TIMEOUT!": 19}

const (
	richValueType  = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue"
	richShapeType  = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure"
	richNS         = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
	richValuePart  = "xl/richdata/rdrichvalue.xml"
	richShapePart  = "xl/richdata/rdrichvaluestructure.xml"
	richValueCT    = "application/vnd.ms-excel.rdrichvalue+xml"
	richShapeCT    = "application/vnd.ms-excel.rdrichvaluestructure+xml"
	errorShape     = `<s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s>`
	xmlHead        = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"
	richValueMeta  = "XLRICHVALUE"
	richMetaTypeEl = `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`
)

// partCase gives a part added its name as Excel writes it.
func partCase(name string) string { return strings.Replace(name, "xl/richdata/", "xl/richData/", 1) }

// richErrors gives, by a cell's vm, the error its rich value is, from the
// workbook's metadata, rich value and structure parts.
func richErrors(meta, values, shapes []byte) map[int]string {
	codes, _ := richValues(meta, values, shapes)
	return codes
}

// A picture in a cell can have the same #VALUE! placeholder as a newer
// error. Follow the same metadata to distinguish the two.
func richValues(meta, values, shapes []byte) (codes map[int]string, pictures map[int]bool) {
	var md struct {
		Types []struct {
			Name string `xml:"name,attr"`
		} `xml:"metadataTypes>metadataType"`
		Future []struct {
			Name string `xml:"name,attr"`
			Bk   []struct {
				RVB []struct {
					I int `xml:"i,attr"`
				} `xml:"extLst>ext>rvb"`
			} `xml:"bk"`
		} `xml:"futureMetadata"`
		Values []struct {
			Rc []struct {
				T int `xml:"t,attr"`
				V int `xml:"v,attr"`
			} `xml:"rc"`
		} `xml:"valueMetadata>bk"`
	}
	var rv struct {
		RV []struct {
			S int      `xml:"s,attr"`
			V []string `xml:"v"`
		} `xml:"rv"`
	}
	var st struct {
		S []struct {
			T string `xml:"t,attr"`
			K []struct {
				N string `xml:"n,attr"`
			} `xml:"k"`
		} `xml:"s"`
	}
	if xml.Unmarshal(meta, &md) != nil || xml.Unmarshal(values, &rv) != nil || xml.Unmarshal(shapes, &st) != nil {
		return nil, nil
	}
	name := map[string]string{}
	for code, n := range errorTypes {
		name[strconv.Itoa(n)] = code
	}
	codes = map[int]string{}
	pictures = map[int]bool{}
	for i, bk := range md.Values {
		for _, rc := range bk.Rc {
			if rc.T < 1 || rc.T > len(md.Types) || md.Types[rc.T-1].Name != richValueMeta {
				continue
			}
			for _, fm := range md.Future {
				if fm.Name != richValueMeta || rc.V < 0 || rc.V >= len(fm.Bk) {
					continue
				}
				for _, b := range fm.Bk[rc.V].RVB {
					if b.I < 0 || b.I >= len(rv.RV) {
						continue
					}
					v := rv.RV[b.I]
					if v.S < 0 || v.S >= len(st.S) {
						continue
					}
					shape := st.S[v.S]
					if shape.T == "_localImage" || shape.T == "_webimage" {
						pictures[i+1] = true
					}
					if shape.T != "_error" {
						continue
					}
					for k, key := range shape.K {
						if key.N == "errorType" && k < len(v.V) && name[v.V[k]] != "" {
							codes[i+1] = name[v.V[k]]
						}
					}
				}
			}
		}
	}
	return codes, pictures
}

// richValuesOf reads them from a workbook's parts, given its relationships.
func (p *pkg) richValuesOf(rels []xRel) (codes map[int]string, pictures map[int]bool) {
	var meta, values, shapes []byte
	for _, r := range rels {
		switch {
		case r.Type == metadataType:
			meta, _ = p.read(r.Target)
		case r.Type == richValueType:
			values, _ = p.read(r.Target)
		case r.Type == richShapeType:
			shapes, _ = p.read(r.Target)
		}
	}
	if meta == nil || values == nil || shapes == nil {
		return nil, nil
	}
	return richValues(meta, values, shapes)
}

var (
	vmAttr    = regexp.MustCompile(`\svm="\d+"`)
	listCount = regexp.MustCompile(`\bcount="\d+"`)
)

// addToList adds an item at the end of a list element of a part and raises
// its count. It gives where the item stands, from 0; false when the part has
// no such list, written plainly.
func addToList(b []byte, open *regexp.Regexp, list, item, add string) ([]byte, int, bool) {
	loc := open.FindIndex(b)
	if loc == nil {
		return b, 0, false
	}
	end := bytes.Index(b[loc[1]:], []byte("</"+list+">"))
	if end < 0 {
		return b, 0, false
	}
	n := countIn(b[loc[0]:], list, item)
	tag := listCount.ReplaceAll(b[loc[0]:loc[1]], []byte(fmt.Sprintf(`count="%d"`, n+1)))
	var out bytes.Buffer
	out.Write(b[:loc[0]])
	out.Write(tag)
	out.Write(b[loc[1] : loc[1]+end])
	out.WriteString(add)
	out.Write(b[loc[1]+end:])
	return out.Bytes(), n, true
}

var (
	typesList  = regexp.MustCompile(`<metadataTypes\b[^>]*[^/]>`)
	futureList = regexp.MustCompile(`<futureMetadata\b[^>]*\bname="XLRICHVALUE"[^>]*[^/]>`)
	valuesList = regexp.MustCompile(`<valueMetadata\b[^>]*[^/]>`)
	rvList     = regexp.MustCompile(`<rvData\b[^>]*[^/]>`)
	shapesList = regexp.MustCompile(`<rvStructures\b[^>]*[^/]>`)
)

// richBook adds errors to a workbook's rich values.
type richBook struct {
	meta, values, shapes string // the parts, lower-cased; new when missing
	parts                map[string][]byte
	vm                   map[string]int
	fresh                []string // parts the package has none of yet
}

func (o *opening) richBook() (*richBook, bool) {
	rb := &richBook{parts: map[string][]byte{}, vm: map[string]int{}}
	get := func(typ, fallback, empty string) (string, bool) {
		for _, r := range o.rels {
			if r.Type == typ {
				b, err := o.p.read(r.Target)
				b, plain := unprefix(b)
				if !plain {
					return "", false
				}
				k := strings.ToLower(r.Target)
				rb.parts[k] = b
				return k, err == nil
			}
		}
		if o.file(fallback) != nil {
			return "", false // there, and not the workbook's
		}
		rb.parts[fallback] = []byte(empty)
		rb.fresh = append(rb.fresh, fallback)
		return fallback, true
	}
	var a, b, c bool
	rb.meta, a = get(metadataType, metadataPart, metadataXML)
	rb.values, b = get(richValueType, richValuePart, xmlHead+`<rvData xmlns="`+richNS+`" count="0"></rvData>`)
	rb.shapes, c = get(richShapeType, richShapePart, xmlHead+`<rvStructures xmlns="`+richNS+`" count="0"></rvStructures>`)
	return rb, a && b && c
}

// add gives the vm of an error, adding it to the parts; false when they are
// written in a way sheets does not add to.
func (rb *richBook) add(code string) (int, bool) {
	if vm, ok := rb.vm[code]; ok {
		return vm, vm > 0
	}
	rb.vm[code] = 0
	n, ok := errorTypes[code]
	if !ok {
		return 0, false
	}
	meta, values, shapes := rb.parts[rb.meta], rb.parts[rb.values], rb.parts[rb.shapes]
	shape := -1
	for i, m := range regexp.MustCompile(`(?s)<s\b.*?</s>|<s\b[^>]*/>`).FindAll(shapes, -1) {
		if string(m) == errorShape {
			shape = i
		}
	}
	if shape < 0 {
		if shapes, shape, ok = addToList(shapes, shapesList, "rvStructures", "s", errorShape); !ok {
			return 0, false
		}
	}
	values, rv, ok := addToList(values, rvList, "rvData", "rv", fmt.Sprintf(`<rv s="%d"><v>%d</v><v>0</v></rv>`, shape, n))
	if !ok {
		return 0, false
	}
	typ := 0
	types := regexp.MustCompile(`<metadataType\s[^>]*>`).FindAll(meta, -1)
	for i, t := range types {
		if bytes.Contains(t, []byte(`name="`+richValueMeta+`"`)) {
			typ = i + 1
		}
	}
	if typ == 0 {
		at := 0
		if meta, at, ok = addToList(meta, typesList, "metadataTypes", "metadataType", richMetaTypeEl); !ok {
			return 0, false
		}
		typ = at + 1
	}
	if futureList.Find(meta) == nil {
		// Before the cells' and values' metadata, after what is there.
		at := -1
		for _, el := range []string{"<cellMetadata", "<valueMetadata", "<extLst", "</metadata>"} {
			if i := bytes.LastIndex(meta, []byte(el)); i >= 0 && el != "<extLst" {
				at = i
				break
			}
		}
		if at < 0 {
			return 0, false
		}
		meta = insertAt(meta, at, `<futureMetadata name="`+richValueMeta+`" count="0"></futureMetadata>`)
	}
	meta, fut, ok := addToList(meta, futureList, "futureMetadata", "bk",
		fmt.Sprintf(`<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb xmlns:xlrd="%s" i="%d"/></ext></extLst></bk>`, richNS, rv))
	if !ok {
		return 0, false
	}
	if valuesList.Find(meta) == nil {
		if i := bytes.LastIndex(meta, []byte("</cellMetadata>")); i >= 0 {
			meta = insertAt(meta, i+len("</cellMetadata>"), `<valueMetadata count="0"></valueMetadata>`)
		} else if i := bytes.LastIndex(meta, []byte("</futureMetadata>")); i >= 0 {
			meta = insertAt(meta, i+len("</futureMetadata>"), `<valueMetadata count="0"></valueMetadata>`)
		}
	}
	meta, vm, ok := addToList(meta, valuesList, "valueMetadata", "bk", fmt.Sprintf(`<bk><rc t="%d" v="%d"/></bk>`, typ, fut))
	// Read back as any reader would, before it is trusted.
	if !ok || richErrors(meta, values, shapes)[vm+1] != code {
		return 0, false
	}
	rb.parts[rb.meta], rb.parts[rb.values], rb.parts[rb.shapes] = meta, values, shapes
	rb.vm[code] = vm + 1
	return vm + 1, true
}

func insertAt(b []byte, at int, s string) []byte {
	return append(append(append([]byte{}, b[:at]...), s...), b[at:]...)
}

// storeErrors gives the errors stored as they are the form Excel gives them.
// One that has no form seen in Excel is left without a value, when a formula
// gives it: the file opens, and Excel computes it. The file is as it was when
// there are none. A calculation chain that is wrong is left out. What Excel would refuse the file made for comes back too,
// as found by looking through it again.
func storeErrors(data []byte, o *opening, has []Refusal, seen map[string]seenPart) ([]byte, []Refusal, error) {
	byPart := map[string]map[string]Refusal{}
	chain, packing := false, false
	for _, r := range has {
		if r.kind == "chain" {
			chain = true
			continue
		}
		if r.kind == "packing" { // made good as the file is put together again
			packing = true
			continue
		}
		if !r.Fixable() {
			continue
		}
		k := strings.ToLower(r.part)
		if byPart[k] == nil {
			byPart[k] = map[string]Refusal{}
		}
		byPart[k][grid.CellName(r.Row, r.Col)] = r
	}
	if len(byPart) == 0 && !chain && !packing {
		return data, has, nil
	}
	stamped := o.p.stamped()
	rb, usable := o.richBook()
	parts := map[string][]byte{}
	for part, cells := range byPart {
		b, err := o.p.read(part)
		if err != nil {
			return nil, nil, err
		}
		b, ok := unprefix(b)
		if !ok {
			continue
		}
		parts[part] = rewriteCells(b, func(ref string) bool { _, ok := cells[ref]; return ok }, func(m []byte, ref string) []byte {
			vm, ok := 0, false
			if usable {
				vm, ok = rb.add(cells[ref].code)
			}
			if !ok && !cells[ref].formula {
				return m
			}
			head := m[:bytes.IndexByte(m, '>')+1]
			body := m[len(head):]
			head = vmAttr.ReplaceAll(head, nil)
			if !ok {
				head = typeAttr.ReplaceAll(head, nil)
				return append(append([]byte{}, head...), valueElem.ReplaceAll(body, nil)...)
			}
			out := append([]byte{}, head[:len(head)-1]...)
			out = append(out, fmt.Sprintf(` vm="%d">`, vm)...)
			return append(out, valueElem.ReplaceAll(body, []byte("<v>#VALUE!</v>"))...)
		})
	}
	added := false
	for _, vm := range rb.vm {
		added = added || vm > 0
	}
	if added {
		for k, b := range rb.parts {
			parts[k] = b
		}
		if err := o.register(rb.fresh, parts); err != nil {
			return nil, nil, err
		}
	}
	if stamped != nil {
		if err := o.p.restamp(parts, stamped.unsure); err != nil {
			return nil, nil, err
		}
	}
	if chain {
		part, rels := o.p.chainPart()
		for _, k := range []string{contentTypes, rels} {
			b := parts[k]
			if b == nil {
				var err error
				if b, err = o.p.read(k); err != nil {
					return nil, nil, err
				}
			}
			parts[k] = withoutChain(b)
		}
		parts[part] = nil
	}
	out, err := o.rezip(parts)
	if err != nil {
		return nil, nil, err
	}
	made, err := openPackage(out)
	if err != nil {
		return nil, nil, err
	}
	left := made.refusals(seen)
	for i := range left {
		if left[i].Fixable() { // what could be done is done
			left[i].Do = "enter the cell again"
		}
	}
	return out, left, nil
}

const contentTypes = "[content_types].xml"

// register tells the package of parts added to it.
func (o *opening) register(fresh []string, parts map[string][]byte) error {
	if len(fresh) == 0 {
		return nil
	}
	about := map[string][2]string{metadataPart: {metadataType, metadataCT}, richValuePart: {richValueType, richValueCT}, richShapePart: {richShapeType, richShapeCT}}
	dir := path.Dir(o.wbPath)
	rels := strings.ToLower(path.Join(dir, "_rels", path.Base(o.wbPath)+".rels"))
	ct, err := o.p.read(contentTypes)
	if err != nil {
		return err
	}
	rb, err := o.p.read(rels)
	if err != nil {
		return err
	}
	ct, _ = unprefix(ct)
	rb, _ = unprefix(rb)
	for i, k := range fresh {
		name := partCase(k)
		a, b := bytes.LastIndex(ct, []byte("</Types>")), bytes.LastIndex(rb, []byte("</Relationships>"))
		if a < 0 || b < 0 {
			return fmt.Errorf("the workbook's list of parts is written in a way sheets cannot add to")
		}
		ct = insertAt(ct, a, `<Override PartName="/`+name+`" ContentType="`+about[k][1]+`"/>`)
		rb = insertAt(rb, b, fmt.Sprintf(`<Relationship Id="rIdSheetsRich%d" Type="%s" Target="/%s"/>`, i+1, about[k][0], name))
	}
	parts[contentTypes], parts[rels] = ct, rb
	return nil
}

// dropValueMeta takes a cell's value metadata off it before it is written:
// excelize would keep it, and with it the cell's old formula (its
// removeFormula passes by a cell that has any), so 5 typed over Excel's
// #SPILL! would be lost. excelize has no call for it; its sheets' fields are
// exported, and TestValueMetadata fails should they change.
func (e *Editor) dropValueMeta(sheet string, row, col int) {
	if c := e.excelCell(sheet, row, col); c.IsValid() {
		for _, name := range []string{"Vm", "Ph", "Cm"} {
			if field := c.FieldByName(name); field.IsValid() && field.CanSet() {
				field.SetZero()
			}
		}
	}
}

// excelCell is the cell itself, not what it displays or what stands at
// the head of a merge. Invalid where there is no such cell.
func (e *Editor) excelCell(sheet string, row, col int) reflect.Value {
	f := e.f.whole("the cell's rich text or metadata")
	ws, ok := f.Sheet.Load(e.parts[sheet])
	if !ok || e.sheetsChanged {
		// A new sheet, or one that changed its name.
		f.GetCellFormula(sheet, "A1")
		ws = nil
		parts := reflect.ValueOf(f).Elem().FieldByName("sheetMap")
		if !parts.IsValid() || parts.Kind() != reflect.Map {
			return reflect.Value{}
		}
		for it := parts.MapRange(); it.Next(); {
			if strings.EqualFold(it.Key().String(), sheet) {
				ws, _ = f.Sheet.Load(it.Value().String())
				break
			}
		}
		if ws == nil {
			return reflect.Value{}
		}
	}
	v := reflect.Indirect(reflect.ValueOf(ws)).FieldByName("SheetData")
	if !v.IsValid() {
		return reflect.Value{}
	}
	rows := v.FieldByName("Row")
	if !rows.IsValid() {
		return reflect.Value{}
	}
	// Rows are stored in order, most often without a gap.
	find := func(at int) (reflect.Value, bool) {
		if at < 0 || at >= rows.Len() {
			return reflect.Value{}, false
		}
		r := rows.Index(at)
		return r, int(r.FieldByName("R").Int()) == row
	}
	if row > rows.Len() && (rows.Len() == 0 || int(rows.Index(rows.Len()-1).FieldByName("R").Int()) < row) {
		return reflect.Value{}
	}
	r, ok := find(row - 1)
	for i := 0; !ok && i < rows.Len(); i++ {
		r, ok = find(i)
	}
	if !ok {
		return reflect.Value{}
	}
	name, cs := grid.CellName(row, col), r.FieldByName("C")
	if col <= cs.Len() && cs.Index(col-1).FieldByName("R").String() == name {
		return cs.Index(col - 1)
	}
	for i := range cs.Len() {
		if c := cs.Index(i); c.FieldByName("R").String() == name {
			return c
		}
	}
	return reflect.Value{}
}

// dropMeta does it for a cell the session is about to write.
func (e *Editor) dropMeta(sheet string, row, col int) {
	for _, lay := range e.layouts {
		if lay != nil && (lay.valueMeta || lay.extra) {
			e.dropValueMeta(sheet, row, col)
			return
		}
	}
}
