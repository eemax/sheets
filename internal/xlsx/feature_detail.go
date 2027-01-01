package xlsx

import (
	"bytes"
	"crypto/sha256"
	"fmt"
	"html"
	"io"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

const (
	FeatureMerge       = "merged_cells"
	FeatureMacro       = "macro"
	FeatureControl     = "control"
	FeatureCellPicture = "picture_in_cell"
)

// Keep identity independent of a producer's part numbers, attribute order
// and namespace prefixes. Only the short description goes into a report.
func featureDigest(b []byte) string {
	h := sha256.Sum256(b)
	return string(h[:])
}

func featureXML(n *node) string {
	if n == nil {
		return ""
	}
	var b strings.Builder
	n.each(func(k *node) {
		if k.is("dxf") {
			normalizeRuleFont(k.kid("font"))
		}
		b.WriteString("<" + local(k.name))
		var attrs []string
		for _, a := range k.attrs {
			if strings.HasPrefix(a.name, "xmlns") {
				continue
			}
			attrs = append(attrs, local(a.name)+"="+strconv.Quote(a.value))
		}
		slices.Sort(attrs)
		for _, a := range attrs {
			b.WriteString(" " + a)
		}
		b.WriteString(">" + strconv.Quote(k.text) + strconv.Itoa(len(k.kids)))
	})
	return featureDigest([]byte(b.String()))
}

// A differential font only changes the properties it names. <b/> means
// bold, not "leave bold alone"; an explicit no turns it off. Excelize also
// writes these properties in a different order from Excel.
func normalizeRuleFont(font *node) {
	if font == nil {
		return
	}
	for _, k := range font.kids {
		switch local(k.name) {
		case "b", "i", "strike", "outline", "shadow", "condense", "extend":
			switch k.get("val") {
			case "true", "1":
				k.drop("val")
			case "false":
				k.set("val", "0")
			}
		case "u":
			if k.get("val") == "single" {
				k.drop("val")
			}
		}
	}
	slices.SortStableFunc(font.kids, func(a, b *node) int {
		return slices.Index(fontOrder, local(a.name)) - slices.Index(fontOrder, local(b.name))
	})
}

var (
	mergedTag = regexp.MustCompile(`<(?:\w+:)?mergeCell\b[^>]*>`)
	vmlObject = regexp.MustCompile(`<x:ClientData\b[^>]*\bObjectType="([^"]+)"`)
)

func (p *pkg) legacyFeatures(sheet, part string, fs []Feature) []Feature {
	rels, _ := p.rels(relsOf(part), path.Dir(part))
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/vmlDrawing") {
			continue
		}
		raw, err := p.read(r.Target)
		if err != nil {
			continue
		}
		looks := map[string]string{}
		vml := canonicalVML(raw)
		for i, j := range shapeSpans(vml) {
			sh := vml[i:j]
			typ := vmlObject.FindSubmatch(sh)
			if typ == nil {
				continue
			}
			attrs := attrsOf(string(openTag.Find(sh)))
			if string(typ[1]) != "Note" {
				what := string(typ[1])
				if what == "Checkbox" {
					what = "check box"
				}
				if what == "Textbox" {
					what = "text box"
				}
				f := Feature{Kind: FeatureControl, Sheet: sheet, Where: attrs["id"], What: what, objectID: strings.TrimPrefix(attrs["id"], "_x0000_s")}
				if a := anchorEl.FindSubmatch(sh); a != nil {
					pos := strings.Split(string(a[1]), ",")
					if len(pos) == 8 {
						f.Where = grid.CellName(1+atoi(strings.TrimSpace(pos[2])), 1+atoi(strings.TrimSpace(pos[0])))
					}
				}
				f.Detail = featureDigest(anchorEl.ReplaceAll(sh, nil))
				fs = append(fs, f)
				continue
			}
			row, col, ok := boxCell(sh)
			if !ok {
				continue
			}
			var fields []string
			for _, s := range strings.Split(attrs["style"], ";") {
				k, v, _ := strings.Cut(strings.TrimSpace(s), ":")
				switch k {
				case "width", "height", "visibility":
					fields = append(fields, k+" "+strings.TrimSpace(v))
				}
			}
			if c := attrs["fillcolor"]; c != "" {
				fields = append(fields, c)
			}
			if bytes.Contains(sh, []byte("<x:Visible")) {
				fields = append(fields, "shown")
			}
			slices.Sort(fields)
			looks[grid.CellName(row, col)] = strings.Join(fields, ", ")
		}
		for i := range fs {
			f := &fs[i]
			if f.Kind == FeatureNote {
				f.Look = looks[f.Where]
			}
		}
	}
	return fs
}

// Capture the object inside its anchor. Absolute positions are compared by
// the caller, while a change of anchor mode, shape, text or image is visible
// even when the name and top-left cell did not change.
func (p *pkg) drawnDetails(part string, b []byte, fs []Feature) {
	rels, _ := p.rels(relsOf(part), path.Dir(part))
	images := map[string]string{}
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/image") {
			continue
		}
		if r.TargetMode == "External" {
			images[r.ID] = r.Target
			continue
		}
		if media, err := p.readSized(r.Target); err == nil {
			images[r.ID] = featureDigest(media)
		}
	}
	root, err := readNode(b)
	if err != nil {
		return
	}
	i := 0
	for _, anchor := range root.kids {
		mode := anchor.get("editAs")
		if mode == "" {
			mode = strings.TrimSuffix(local(anchor.name), "Anchor")
		}
		anchor.each(func(n *node) {
			if i >= len(fs) {
				return
			}
			switch local(n.name) {
			case "pic", "sp", "cxnSp", "graphicFrame", "contentPart":
			default:
				return
			}
			f := &fs[i]
			i++
			if f.Kind == FeatureChart {
				return
			}
			f.Look = mode
			n.each(func(k *node) {
				if k.is("cNvPr") {
					k.drop("id")
				}
				if k.is("off") {
					k.drop("x", "y")
				}
				if k.is("blip") {
					for j, a := range k.attrs {
						if local(a.name) == "embed" || local(a.name) == "link" {
							if digest, ok := images[a.value]; ok {
								k.attrs[j].value = digest
							}
						}
					}
				}
				if k.is("cNvSpPr") && truthy(k.get("txBox")) || k.is("txBody") {
					f.TextBox = true
				}
			})
			f.Detail = featureXML(n)
		})
	}
}

func (p *pkg) workbookFeatures(rels []xRel) (fs []Feature) {
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/vbaProject") {
			if b, err := p.readSized(r.Target); err == nil {
				fs = append(fs, Feature{Kind: FeatureMacro, Where: "workbook", What: "VBA project", Detail: featureDigest(b)})
			}
		}
	}
	return fs
}

func validationLook(a map[string]string) string {
	var options []string
	for _, k := range []string{"allowBlank", "showDropDown", "showInputMessage", "showErrorMessage", "errorTitle", "error", "promptTitle", "prompt", "errorStyle", "imeMode"} {
		v := html.UnescapeString(a[k])
		if k == "allowBlank" || strings.HasPrefix(k, "show") {
			if !truthy(v) {
				continue
			}
			v = "yes"
		}
		if v != "" && !(k == "errorStyle" && v == "stop") && !(k == "imeMode" && v == "noControl") {
			options = append(options, k+"="+v)
		}
	}
	return strings.Join(options, ", ")
}

func (p *pkg) differentialLooks(rels []xRel) []string {
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/styles") {
			continue
		}
		b, err := p.readSized(r.Target)
		if err != nil {
			continue
		}
		b, _ = unprefix(b)
		if !bytes.Contains(b, []byte("<dxfs")) {
			continue
		}
		start, end := bytes.Index(b, []byte("<dxfs")), bytes.Index(b, []byte("</dxfs>"))
		if end <= start {
			continue
		}
		n, err := readNode(b[start : end+len("</dxfs>")])
		if err != nil {
			continue
		}
		var looks []string
		for _, d := range n.kids {
			if d.is("dxf") {
				looks = append(looks, featureXML(d))
			}
		}
		return looks
	}
	return nil
}

func ruleDetail(a map[string]string, body string, looks []string) string {
	s := ""
	if id, err := strconv.Atoi(a["dxfId"]); err == nil {
		if id >= 0 && id < len(looks) {
			s = looks[id]
		} else {
			s = fmt.Sprintf("format %d", id)
		}
	}
	for _, k := range []string{"stopIfTrue", "aboveAverage", "equalAverage", "stdDev"} {
		if a[k] != "" {
			s += k + "=" + a[k]
		}
	}
	if strings.Contains(body, "dataBar") || strings.Contains(body, "colorScale") || strings.Contains(body, "iconSet") || strings.Contains(body, "dxf") {
		if n, err := readNode([]byte("<rule>" + body + "</rule>")); err == nil {
			s += featureXML(n)
		}
	}
	return s
}

// The style index leads to an XF complement. Its cell control is in the
// feature property bag, separate from both the boolean and the drawing.
func (p *pkg) checkStyles(rels []xRel) map[int]bool {
	var bag, styles string
	for _, r := range rels {
		switch path.Base(r.Type) {
		case "FeaturePropertyBag":
			bag = r.Target
		case "styles":
			styles = r.Target
		}
	}
	if bag == "" {
		return nil
	}
	b, _ := p.readSized(bag)
	bags, err := readNode(b)
	if err != nil {
		return nil
	}
	link := func(id *node) *node {
		if id == nil {
			return nil
		}
		i, err := strconv.Atoi(id.text)
		if err != nil || i < 0 || i >= len(bags.kids) {
			return nil
		}
		return bags.kids[i]
	}
	boxes := map[string]bool{}
	for _, list := range bags.kids {
		if list.get("type") != "XFComplements" || list.kid("a") == nil {
			continue
		}
		for i, ref := range list.kid("a").kids {
			xf := link(ref)
			controls := link(xf.kid("bagId"))
			if link(controls.kid("bagId")).get("type") == "Checkbox" {
				boxes[strconv.Itoa(i)] = true
			}
		}
	}
	if len(boxes) == 0 {
		return nil
	}
	b, _ = p.readSized(styles)
	st, err := readNode(b)
	if err != nil || st.kid("cellXfs") == nil {
		return nil
	}
	out := map[int]bool{}
	for i, xf := range st.kid("cellXfs").kids {
		xf.each(func(n *node) {
			if n.is("xfComplement") && boxes[n.get("i")] {
				out[i] = true
			}
		})
	}
	return out
}

// Only workbooks that have picture metadata or a checkbox style need a
// pass over sheetData. Rows and cells need not give their own numbers.
func (p *pkg) cellFeatures(sheet, part string, rich map[int]grid.Cell, boxes map[int]bool) (out []Feature, err error) {
	if len(boxes) == 0 && len(rich) == 0 {
		return nil, nil
	}
	err = p.readPart(part, func(x *scanner) error {
		out = nil
		row, col := 0, 0
		for {
			err := x.next()
			if err == io.EOF {
				return nil
			}
			if err != nil {
				return err
			}
			x.match()
			if x.kind != startToken {
				continue
			}
			if x.depth == 3 && string(x.name) == "row" {
				work.Poll()
				row, col = row+1, 0
				if r := atoi(string(x.attr("r"))); r > 0 {
					row = r
				}
			}
			if x.depth != 4 || string(x.name) != "c" {
				continue
			}
			col++
			if _, c, ok := grid.ParseCell(string(x.attr("r"))); ok {
				col = c
			}
			if vm := x.attr("vm"); vm != nil {
				if pic := rich[atoi(string(vm))]; pic.Kind == grid.Picture {
					out = append(out, Feature{Kind: FeatureCellPicture, Sheet: sheet, Where: grid.CellName(row, col), What: grid.Truncate(pic.PictureLabel(), 80), Detail: featureDigest([]byte(pic.Text))})
				}
			}
			if len(boxes) > 0 && boxes[atoi(string(x.attr("s")))] {
				out = append(out, Feature{Kind: FeatureControl, Sheet: sheet, Where: grid.CellName(row, col), What: "check box"})
			}
		}
	})
	return
}

// InfoFeatures gives info the kinds present without requesting a file.
// Typed cells leave the drawings and other non-cell parts alone. A thin
// edit has those parts already, but its rows are only in memory.
func InfoFeatures(file string, wb *grid.Workbook) ([]Feature, Protection, error) {
	st, _ := HeldState(file)
	base := st
	for base != nil {
		base.mu.Lock()
		q := base.quick
		base.mu.Unlock()
		if q == nil {
			break
		}
		base = q.prev
	}
	var data []byte
	var err error
	if base == nil {
		data, err = readFile(file)
	} else {
		data, _, err = base.side()
	}
	if err != nil {
		return nil, Protection{}, err
	}
	u := Unpack(data)
	fs, _, err := u.FeaturesWithin(0)
	if err != nil || base == nil || base == st && !base.Unwritten() {
		return fs, u.Protection(), err
	}
	o, err := openPackage(data)
	if err != nil {
		return nil, Protection{}, err
	}
	if o.rel(richValueType) != "" {
		fs = slices.DeleteFunc(fs, func(f Feature) bool { return f.Kind == FeatureCellPicture })
		for _, sh := range wb.Sheets {
			for row := 1; row <= sh.Rows(); row++ {
				work.Poll()
				if slices.ContainsFunc(sh.Row(row), func(c grid.Cell) bool { return c.Kind == grid.Picture }) {
					fs = append(fs, Feature{Kind: FeatureCellPicture})
					break
				}
			}
		}
	}
	if boxes := o.p.checkStyles(o.rels); len(boxes) > 0 && base.Unwritten() {
		_, lays, err := st.laid()
		if err != nil {
			return nil, Protection{}, err
		}
		for _, l := range lays {
			if l.looks == nil {
				continue
			}
			for _, row := range l.looks.rows {
				work.Poll()
				if slices.ContainsFunc(row.cells, func(id int32) bool { return boxes[int(id)] }) {
					fs = append(fs, Feature{Kind: FeatureControl, What: "check box"})
					return fs, u.Protection(), nil
				}
			}
		}
	}
	return fs, u.Protection(), nil
}
