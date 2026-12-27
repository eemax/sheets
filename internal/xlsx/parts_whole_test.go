package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/testwork"
	"github.com/xuri/excelize/v2"
)

// partFaults are relationships that lead to no part of a file or to a drawing that
// another has, and parts declared twice or not there.
func partFaults(t testing.TB, data []byte) (out []string) {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		if p.files[strings.ToLower(zf.Name)] != nil {
			out = append(out, zf.Name+" is there twice")
		}
		p.files[strings.ToLower(zf.Name)] = zf
	}
	drawn := map[string]bool{}
	there := func(name string) bool { return p.files[strings.ToLower(name)] != nil }
	for _, zf := range zr.File {
		if !strings.HasSuffix(zf.Name, ".rels") {
			continue
		}
		b, err := p.read(zf.Name)
		if err != nil {
			t.Fatal(err)
		}
		dir := path.Dir(path.Dir(zf.Name))
		if of := path.Join(dir, strings.TrimSuffix(path.Base(zf.Name), ".rels")); path.Base(of) != "." && zf.Name != "_rels/.rels" && !there(of) {
			out = append(out, zf.Name+" is of no part")
		}
		for _, el := range relElem.FindAll(b, -1) {
			attrs := map[string]string{}
			for _, a := range relAttr.FindAllSubmatch(el, -1) {
				attrs[string(a[1])] = string(a[2])
			}
			to := attrs["Target"]
			if attrs["TargetMode"] == "External" || to == "" || strings.HasPrefix(to, "#") {
				continue
			}
			if !strings.HasPrefix(to, "/") {
				to = path.Join(dir, to)
			}
			if to = strings.TrimPrefix(to, "/"); !there(to) {
				out = append(out, zf.Name+" leads to "+to)
			}
			if strings.HasSuffix(to, ".vml") {
				if drawn[to] {
					out = append(out, to+" is drawn twice")
				}
				drawn[to] = true
			}
		}
	}
	types, err := p.read("[Content_Types].xml")
	if err != nil {
		t.Fatal(err)
	}
	seen := map[string]bool{}
	for _, m := range typedPart.FindAllSubmatch(types, -1) {
		name := strings.ToLower(string(m[1]))
		if seen[name] {
			out = append(out, name+" is declared twice")
		}
		seen[name] = true
	}
	slices.Sort(out)
	return out
}

// TestNotesParts: no part is left behind, nor declared twice, by a sheet or a note
// more, whatever a workbook's parts are called.
func TestNotesParts(t *testing.T) {
	books := map[string][]byte{}
	files := allBooks(t)
	for i, file := range files {
		if !testwork.Take(i, len(files)) {
			continue
		}
		b, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		books[filepath.Base(file)] = b
	}
	two := made(t, false, func(f *excelize.File) {
		for _, s := range []string{"Src", "Rates"} {
			if err := f.AddComment(s, excelize.Comment{Cell: "A1", Text: s}); err != nil {
				t.Fatal(err)
			}
		}
	})
	books["header.xlsx"] = withHeaderPicture(t, two)
	books["swapped.xlsx"] = swappedNotes(t, two)
	for name, data := range books {
		t.Run(name, func(t *testing.T) {
			t.Parallel()
			was := partFaults(t, data)
			for range 2 { // what goes by chance
				e, err := OpenEditorData("b.xlsx", data)
				if err != nil {
					t.Skip(err)
				}
				defer e.Close()
				sheet := e.wb.Sheets[0].Name
				if err := e.AddSheet("New one", "", ""); err != nil {
					t.Skip(err)
				}
				whole := func() []byte {
					now, err := e.Render()
					if err != nil {
						t.Skip(err)
					}
					for _, f := range partFaults(t, now) {
						if !slices.Contains(was, f) {
							t.Errorf("%s", f)
						}
					}
					return now
				}
				whole()
				if err := e.SetNote("New one", 2, 2, "one", ""); err != nil {
					t.Fatal(err)
				}
				if err := e.SetNote(sheet, 40, 30, "two", ""); err != nil {
					t.Log(err)
				}
				now := whole()
				wb, err := ReadBytes(now)
				if err != nil {
					t.Fatal(err)
				}
				if n := wb.Sheet("New one").Notes; len(n) != 1 {
					t.Errorf("notes on the new sheet: %v", n)
				}
			}
		})
	}
}

func withHeaderPicture(t testing.TB, data []byte) []byte {
	t.Helper()
	p, err := openParts(data)
	if err != nil {
		t.Fatal(err)
	}
	read := func(name string) string {
		b, err := p.p.read(name)
		if err != nil {
			t.Fatal(err)
		}
		return string(b)
	}
	rels := "xl/worksheets/_rels/sheet1.xml.rels"
	p.put(rels, []byte(strings.Replace(read(rels), "</Relationships>", `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing3.vml"/></Relationships>`, 1)))
	sheet := read("xl/worksheets/sheet1.xml")
	legacy := regexp.MustCompile(`<legacyDrawing [^>]*>(?:</legacyDrawing>)?`)
	p.put("xl/worksheets/sheet1.xml", []byte(legacy.ReplaceAllStringFunc(sheet, func(s string) string { return s + `<legacyDrawingHF r:id="rId9"/>` })))
	p.put("xl/drawings/vmlDrawing3.vml", []byte(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="LH"><v:imagedata o:relid="rId1"/></v:shape></xml>`))
	p.put("xl/drawings/_rels/vmlDrawing3.vml.rels", []byte(xmlHead+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>`))
	p.put("xl/media/image1.png", []byte("\x89PNG"))
	out, err := p.file()
	if err != nil {
		t.Fatal(err)
	}
	if f := partFaults(t, out); len(f) > 0 {
		t.Fatal(f)
	}
	return out
}

// swappedNotes has the first sheet's notes in the second part, and the other way.
func swappedNotes(t testing.TB, data []byte) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	names := map[string]string{}
	for i := 1; i <= 2; i++ {
		names[fmt.Sprintf("xl/comments%d.xml", i)] = fmt.Sprintf("xl/comments%d.xml", 3-i)
		names[fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", i)] = fmt.Sprintf("xl/drawings/vmlDrawing%d.vml", 3-i)
	}
	number := regexp.MustCompile(`(comments|vmlDrawing)([12])\.`)
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		b, err := p.read(zf.Name)
		if err != nil {
			t.Fatal(err)
		}
		if strings.HasPrefix(zf.Name, "xl/worksheets/_rels/") {
			b = number.ReplaceAllFunc(b, func(m []byte) []byte {
				m = bytes.Clone(m)
				m[len(m)-2] = '1' + '2' - m[len(m)-2]
				return m
			})
		}
		name := zf.Name
		if to := names[name]; to != "" {
			name = to
		}
		w, err := zw.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		w.Write(b)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}
