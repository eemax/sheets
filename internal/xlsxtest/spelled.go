package xlsxtest

import (
	"archive/zip"
	"bytes"
	"cmp"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

const sharedPart = "xl/sharedStrings.xml" // looked at in the cells that show them

// SameSpelledOut is SameParts for two files that say the same and may spell it otherwise:
// an element without content in one tag or in two, attributes in any order, 1 or true, a
// part named from the root or from the folder it is named in, relations by other ids, a text
// in its cell or among the shared ones, a row or a cell that says nothing or none, a number. One
// command writes a sheet around its rows and leaves them as they were spelled, a batch has
// an editor write them anew. All else has to be equal, blanks in a text included.
func SameSpelledOut(a, b []byte) error {
	if SameParts(a, b) == nil {
		return nil
	}
	x, err := zip.NewReader(bytes.NewReader(a), int64(len(a)))
	if err != nil {
		return err
	}
	y, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		return err
	}
	parts := func(z *zip.Reader) (map[string]string, []string) {
		m := map[string]string{}
		var names []string
		for _, f := range z.File {
			if strings.HasSuffix(f.Name, "/") {
				continue
			}
			if m[f.Name] = content(f); f.Name != sharedPart {
				names = append(names, f.Name)
			}
		}
		slices.Sort(names)
		return m, names
	}
	p, in := parts(x)
	q, held := parts(y)
	if !slices.Equal(in, held) {
		return fmt.Errorf("the file has parts %v\nheld %v", in, held)
	}
	for _, name := range in {
		s, t := times.ReplaceAllString(p[name], ""), times.ReplaceAllString(q[name], "")
		if s == t && !strings.HasPrefix(name, "xl/worksheets/") {
			continue
		}
		if !strings.HasSuffix(name, ".xml") && !strings.HasSuffix(name, ".rels") && !strings.HasSuffix(name, ".vml") {
			return fmt.Errorf("%s is another one", name)
		}
		v, err1 := spelledOut(name, s, p)
		w, err2 := spelledOut(name, t, q)
		if err := cmp.Or(err1, err2); err != nil {
			return fmt.Errorf("%s: %w", name, err)
		}
		if strings.HasSuffix(name, ".rels") || name == "[Content_Types].xml" { // lists without an order
			slices.Sort(v)
			slices.Sort(w)
		}
		for i := range max(len(v), len(w)) {
			if i >= len(v) || i >= len(w) || v[i] != w[i] {
				from := max(i-3, 0)
				return fmt.Errorf("%s is another one:\n%.400q\nheld\n%.400q", name, v[min(from, len(v)):min(i+4, len(v))], w[min(from, len(w)):min(i+4, len(w))])
			}
		}
	}
	return nil
}

var (
	bareRow  = regexp.MustCompile(`^<\S* row  r="\d+">$`)
	bareCell = regexp.MustCompile(`^<\S* c  r="[A-Z]+\d+">$`)
	lookBy   = regexp.MustCompile(`<([a-z]+:)?(col|row)\s[^>]*\s(style|s)="[1-9]`)
)

// spelledOut gives a part's elements and texts, each in one spelling.
func spelledOut(part, s string, parts map[string]string) (out []string, err error) {
	rels := map[string]string{}
	if !strings.HasSuffix(part, ".rels") {
		dir, base := path.Split(part)
		if r := parts[dir+"_rels/"+base+".rels"]; r != "" {
			d := xml.NewDecoder(strings.NewReader(r))
			for {
				t, err := d.Token()
				if errors.Is(err, io.EOF) {
					break
				}
				if err != nil {
					return nil, err
				}
				if e, ok := t.(xml.StartElement); ok && e.Name.Local == "Relationship" {
					rels[attr(e, "Id")] = target(dir+"_rels/"+base+".rels", e)
				}
			}
		}
	}
	var texts [][]string
	if strings.HasPrefix(part, "xl/worksheets/") {
		if texts, err = sharedTexts(parts[sharedPart]); err != nil {
			return nil, err
		}
	}
	styled := lookBy.MatchString(s) // then a cell that says nothing shows less than none
	shown := false                  // the cell's value is the number of a text
	kept := true                    // the text's outer blanks count
	inCell := false                 // and was replaced by it
	d := xml.NewDecoder(strings.NewReader(s))
	for {
		t, err := d.Token()
		if errors.Is(err, io.EOF) {
			return out, nil
		}
		if err != nil {
			return nil, err
		}
		switch t := t.(type) {
		case xml.StartElement:
			if (t.Name.Local == "Relationship" || t.Name.Local == "Override") && strings.HasSuffix(attr(t, "Target")+attr(t, "PartName"), "sharedStrings.xml") {
				if err := d.Skip(); err != nil {
					return nil, err
				}
				continue
			}
			kept = t.Name.Local != "t"
			var attrs []string
			for _, a := range t.Attr {
				v := a.Value
				switch {
				case t.Name.Local == "row" && (a.Name.Local == "spans" || a.Name.Local == "dyDescent"):
					continue // hints
				case (t.Name.Local == "row" || t.Name.Local == "c") && (v == "0" || v == "false" || a.Name.Local == "t" && v == "n"):
					continue // as said by saying nothing
				case t.Name.Local == "t" && a.Name.Local == "space":
					kept = v == "preserve" // the text is compared, blanks and all
					continue
				case a.Name.Space == "xmlns" || a.Name.Local == "xmlns":
					continue // what a prefix stands for is in the names
				case t.Name.Local == "Relationship" && a.Name.Local == "Id":
					continue
				case t.Name.Local == "Relationship" && a.Name.Local == "Target":
					v = target(part, t)
				case strings.HasSuffix(a.Name.Space, "/relationships") && rels[v] != "":
					v = rels[v]
				case t.Name.Local == "c" && a.Name.Local == "t" && v == "s":
					v = "inlineStr"
				case v == "true":
					v = "1"
				case v == "false":
					v = "0"
				}
				attrs = append(attrs, fmt.Sprintf("%s %s=%q", a.Name.Space, a.Name.Local, v))
			}
			slices.Sort(attrs)
			if t.Name.Local == "c" {
				shown = attr(t, "t") == "s"
			}
			out = append(out, "<"+t.Name.Space+" "+t.Name.Local+" "+strings.Join(attrs, " ")+">")
		case xml.EndElement:
			end := t.Name.Local
			if end == "c" {
				shown = false // what follows the cells, a rule's 0, is a number
			}
			if inCell && end == "v" {
				end, inCell = "is", false
			}
			// LibreOffice writes empty print headers and footers. Excelize
			// omits them. Even one space of actual content must still compare.
			switch end {
			case "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter":
				if n := len(out) - 1; strings.HasPrefix(part, "xl/worksheets/") && out[n] == "<"+t.Name.Space+" "+end+" >" {
					out = out[:n]
					continue
				}
			}
			if n := len(out) - 1; end == "row" && bareRow.MatchString(out[n]) || end == "c" && !styled && bareCell.MatchString(out[n]) {
				out = out[:n]
				continue
			}
			out = append(out, "</"+end+">")
		case xml.CharData:
			// A newline between the XML declaration and the root element
			// is outside the document's content.
			if len(out) == 0 && strings.TrimSpace(string(t)) == "" {
				continue
			}
			if !kept && strings.TrimSpace(string(t)) != string(t) {
				out = append(out, "' (loses its outer blanks)")
			}
			if n := len(out) - 1; n >= 0 && strings.HasPrefix(out[n], "'") {
				out[n] += string(t)
			} else if i, err := strconv.Atoi(string(t)); err == nil && shown && i < len(texts) {
				// As one that stands in its cell.
				out = append(append(out[:n], strings.Replace(out[n], " v >", " is >", 1)), texts[i]...)
				inCell = true
			} else if x, err := strconv.ParseFloat(string(t), 64); err == nil && n >= 0 && strings.HasSuffix(out[n], " v >") {
				out = append(out, "'"+strconv.FormatFloat(x, 'g', -1, 64))
			} else {
				out = append(out, "'"+string(t))
			}
		}
	}
}

// sharedTexts are the shared strings by their numbers, as spelledOut gives them.
func sharedTexts(s string) (texts [][]string, err error) {
	if s == "" {
		return nil, nil
	}
	all, err := spelledOut(sharedPart, s, nil)
	from := 0
	for i, t := range all {
		switch {
		case strings.HasPrefix(t, "<") && strings.HasSuffix(t, " si >"):
			from = i + 1
		case t == "</si>":
			texts = append(texts, all[from:i])
		}
	}
	return texts, err
}

// target is the part a relation names, from the root.
func target(rels string, e xml.StartElement) string {
	to := attr(e, "Target")
	if attr(e, "TargetMode") == "External" {
		return to
	}
	if strings.HasPrefix(to, "/") {
		return path.Clean(to)
	}
	return path.Join("/", path.Dir(path.Dir(rels)), to)
}
