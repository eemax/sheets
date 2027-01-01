package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

const buttonVML = `<v:shapetype id="_x0000_t201" o:spt="201"/><v:shape id="Button 1" o:spid="_x0000_s1025" type="#_x0000_t201"><x:ClientData ObjectType="Button"><x:FmlaMacro>[0]!Press</x:FmlaMacro></x:ClientData></v:shape>`

// Like a visible, coloured note with a custom width and height. The anchor
// starts over B3; deleting B3's note must not delete this one on B2.
const greenBox = `<v:shape id="_x0000_s1026" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:300pt;height:187.5pt;z-index:1;visibility:visible" fillcolor="#CCFFCC" o:insetmode="auto"><v:fill color2="#CCFFCC"/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 2, 7, 7, 12, 16, 2</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>1</x:Column><x:Visible/></x:ClientData></v:shape>`

func boxBook(t *testing.T) string {
	t.Helper()
	file := filepath.Join(t.TempDir(), "notes.xlsx")
	f := excelize.NewFile()
	_, err := f.NewSheet("Other")
	must(t, err)
	for i, key := range []string{"Key", "z", "a"} {
		must(t, f.SetCellStr("Sheet1", grid.CellName(i+1, 1), key))
	}
	must(t, f.AddComment("Sheet1", excelize.Comment{Cell: "B2", Author: "One", Text: "Green"}))
	must(t, f.AddComment("Sheet1", excelize.Comment{Cell: "B3", Author: "Two", Text: "Yellow"}))
	must(t, f.SaveAs(file))
	must(t, f.Close())
	rewriteParts(t, file, func(name string, b []byte) []byte {
		if strings.HasSuffix(name, ".vml") {
			b = bytes.Replace(b, noteShape.Find(b), []byte(buttonVML+greenBox), 1)
			b = bytes.Replace(b, []byte(` id="_x0000_s1025"`), []byte(` id="_x0000_s1027"`), 1)
		}
		return b
	})
	return file
}

func TestNoteBoxFollowsCell(t *testing.T) {
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := boxBook(t)
		const sheet = "Sheet1"
		check := func(edit func(bothEditor) error, want string, other string) {
			t.Helper()
			e := open(file)
			must(t, edit(e))
			must(t, e.Save(false))
			validPackage(t, file)
			data, err := os.ReadFile(file)
			must(t, err)
			for i, expected := range []string{want, other} {
				part := []string{"xl/drawings/vmlDrawing1.vml", "xl/drawings/vmlDrawing2.vml"}[i]
				if i == 1 && expected == "" {
					continue
				}
				b := []byte(partOf(t, data, part))
				if i == 0 && (!bytes.Contains(b, []byte(buttonVML)) || !hasNoteShapeType.Match(b)) {
					t.Fatalf("button or type lost: %s", b)
				}
				ids := map[string]bool{}
				found := map[string]bool{}
				for _, sh := range noteShape.FindAll(b, -1) {
					for _, m := range shapeID.FindAllSubmatch(sh, -1) {
						id := string(m[1])
						if ids[id] {
							t.Fatalf("shape %s reused in %s", id, b)
						}
						ids[id] = true
					}
					if !noteType.Match(sh) {
						continue
					}
					r, c, ok := boxCell(sh)
					cell := grid.CellName(r, c)
					if !ok || found[cell] {
						t.Fatalf("bad box: %s", sh)
					}
					found[cell] = true
					if !strings.Contains(" "+expected+" ", " "+cell+" ") {
						continue
					}
					for _, s := range []string{"width:300pt;height:187.5pt", "visibility:visible", `fillcolor="#CCFFCC"`, "<x:Visible/>", "<x:Anchor>" + anchorAt(r, c) + "</x:Anchor>"} {
						if !bytes.Contains(sh, []byte(s)) {
							t.Fatalf("%s: missing %s in %s", cell, s, sh)
						}
					}
				}
				for _, cell := range strings.Fields(expected) {
					if !found[cell] {
						t.Fatalf("no box for %s in %s", cell, b)
					}
				}
				comments := partOf(t, data, []string{"xl/comments1.xml", "xl/comments2.xml"}[i])
				if len(found) != strings.Count(comments, "<comment ") {
					t.Fatalf("boxes at %v, comments %s", found, comments)
				}
				if len(strings.Fields(expected)) != strings.Count(string(b), "visibility:visible") {
					t.Fatalf("extra visible box: %s", b)
				}
			}
		}
		check(func(e bothEditor) error { _, err := e.SortRange(sheet, rng("A2:B3"), []SortKey{{Col: 1}}); return err }, "B3", "")
		check(func(e bothEditor) error {
			_, err := e.CopyRange(sheet, rng("B3"), sheet, rng("D4"), CopyOptions{})
			return err
		}, "B3 D4", "")
		check(func(e bothEditor) error { _, err := e.MoveRange(sheet, rng("B3"), sheet, rng("B2")); return err }, "B2 D4", "")
		check(func(e bothEditor) error { return e.InsertRows(sheet, 2, 2) }, "B4 D6", "")
		check(func(e bothEditor) error { return e.InsertCols(sheet, 2, 1) }, "C4 E6", "")
		check(func(e bothEditor) error { return e.DeleteCols(sheet, 1, 1) }, "B4 D6", "")
		check(func(e bothEditor) error { return e.DeleteRows(sheet, 1, 1) }, "B3 D5", "")
		check(func(e bothEditor) error {
			_, err := e.ClearRange(sheet, rng("B3"), ClearWhat{Contents: true})
			return err
		}, "B3 D5", "")
		check(func(e bothEditor) error { return e.SetNote(sheet, 4, 2, "Another", "Writer") }, "B3 D5", "")
		check(func(e bothEditor) error { _, err := e.ClearRange(sheet, rng("B4"), ClearWhat{Notes: true}); return err }, "B3 D5", "")
		check(func(e bothEditor) error {
			_, err := e.CopyRange(sheet, rng("D5"), "Other", rng("A1"), CopyOptions{})
			return err
		}, "B3 D5", "A1")
		check(func(e bothEditor) error { _, err := e.MoveRange(sheet, rng("B3"), "Other", rng("A3")); return err }, "D5", "A1 A3")
		check(func(e bothEditor) error { _, err := e.ClearRange(sheet, rng("D5"), ClearWhat{Notes: true}); return err }, "", "A1 A3")
	})
}

func anchorAt(row, col int) string {
	return fmt.Sprintf("%d, 15, %d, 7, %d, 12, %d, 2", col-1, row, col+5, row+14)
}

func TestNoteBesideButton(t *testing.T) {
	file := boxBook(t)
	rewriteParts(t, file, func(name string, b []byte) []byte {
		switch name {
		case "xl/drawings/vmlDrawing1.vml":
			return []byte(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:o="urn:schemas-microsoft-com:office:office">` + buttonVML + "</xml>")
		case "xl/comments1.xml":
			return nil
		case "xl/worksheets/_rels/sheet1.xml.rels":
			return regexp.MustCompile(`<Relationship [^>]*/comments"[^>]*>(?:</Relationship>)?`).ReplaceAll(b, nil)
		case "[Content_Types].xml":
			return regexp.MustCompile(`<Override [^>]*comments[^>]*>(?:</Override>)?`).ReplaceAll(b, nil)
		}
		return b
	})
	e, err := OpenEditor(file, false)
	must(t, err)
	must(t, e.SetNote("Sheet1", 8, 2, "First", "Writer"))
	must(t, e.SetNote("Sheet1", 9, 2, "Second", "Writer"))
	must(t, e.Save(false))
	validPackage(t, file)
	b, err := os.ReadFile(file)
	must(t, err)
	ps, err := parts(b)
	must(t, err)
	for name, v := range ps {
		if strings.HasSuffix(name, ".vml") {
			if !bytes.Contains(v, []byte(buttonVML)) || !hasNoteShapeType.Match(v) || len(noteShape.FindAll(v, -1)) != 3 || bytes.Count(v, []byte("_x0000_s1025")) != 1 {
				t.Fatalf("damaged drawing: %s", v)
			}
		}
	}
}

func TestFirstNotesOnSeveralSheets(t *testing.T) {
	file := writeBook(t, [][]string{{"Item"}, {"A"}})
	e, err := OpenEditor(file, false)
	must(t, err)
	_, _, err = e.EnsureSheet("Other")
	must(t, err)
	must(t, e.SetNote("Data", 2, 1, "Here", "First"))
	must(t, e.SetNote("Other", 3, 2, "There", "Second"))
	must(t, e.Save(false))
	validPackage(t, file)
	if got := notesOn(t, file); got != "Data!A2 Here; Other!B3 There" {
		t.Fatal(got)
	}
}

func TestMoveNoteRefs(t *testing.T) {
	in := `<t:ThreadedComments xmlns:t="urn:threads"><t:threadedComment ref='B2' id="a"/><t:threadedComment ref="B3" id="b"><t:text>Keep</t:text></t:threadedComment></t:ThreadedComments>`
	got := moveThreads([]byte(in), []threadMove{{move: func(r, c int) (int, int, bool) { return r - 1, c + 1, r != 2 }}})
	if !strings.Contains(string(got), `ref="C2"`) || !strings.Contains(string(got), "Keep") || strings.Contains(string(got), `id="a"`) {
		t.Fatalf("%s", got)
	}
}

func TestNoteBoxAtEdge(t *testing.T) {
	b := []byte(strings.Replace(greenBox, "1, 15, 2, 7, 7, 12, 16, 2", "0, 15, 0, 7, 6, 12, 14, 2", 1))
	got := placeBox(b, 1, 1)
	if !bytes.Contains(got, []byte("0, 15, 0, 7, 6, 12, 14, 2")) {
		t.Fatalf("%s", got)
	}
}

func TestThreadNotOverwritten(t *testing.T) {
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := copyOfFile(t, "testdata/threads.xlsx")
		for _, move := range []bool{false, true} {
			e := open(file)
			var err error
			if move {
				_, err = e.MoveRange("Data", rng("A1"), "Data", rng("B3"))
			} else {
				_, err = e.CopyRange("Data", rng("A1"), "Data", rng("B3"), CopyOptions{})
			}
			if err == nil || !strings.Contains(err.Error(), "comment thread") {
				t.Fatalf("move=%t: %v", move, err)
			}
		}
	})
}

func TestNoteNamespacesTravel(t *testing.T) {
	file := boxBook(t)
	rewriteParts(t, file, func(name string, b []byte) []byte {
		if name == "xl/comments1.xml" {
			return []byte(`<m:comments xmlns:m="` + mainNS + `"><m:authors><m:author>One</m:author></m:authors><m:commentList xmlns:q="urn:extra"><m:comment ref='B2' authorId='0' q:mark="special"><m:text><m:t>Green</m:t></m:text></m:comment></m:commentList></m:comments>`)
		}
		return b
	})
	e, err := OpenEditor(file, false)
	must(t, err)
	_, err = e.CopyRange("Sheet1", rng("B2"), "Other", rng("D5"), CopyOptions{})
	must(t, err)
	must(t, e.SetNote("Sheet1", 4, 2, "Another", "Two"))
	must(t, e.Save(false))
	validPackage(t, file)
	data, err := os.ReadFile(file)
	must(t, err)
	for _, name := range []string{"xl/comments1.xml", "xl/comments2.xml"} {
		dec := xml.NewDecoder(strings.NewReader(partOf(t, data, name)))
		mark := false
		for {
			tok, err := dec.Token()
			if err == io.EOF {
				break
			}
			must(t, err)
			if el, ok := tok.(xml.StartElement); ok {
				if el.Name.Space != mainNS {
					t.Errorf("%s: %s not in sheet namespace", name, el.Name.Local)
				}
				for _, a := range el.Attr {
					if a.Name.Space == "urn:extra" && a.Value == "special" {
						mark = true
					}
				}
			}
		}
		if !mark {
			t.Errorf("%s: note lost its extension attribute", name)
		}
	}
}

func TestNoteWithoutDrawing(t *testing.T) {
	file := boxBook(t)
	rewriteParts(t, file, func(name string, b []byte) []byte {
		switch name {
		case "xl/drawings/vmlDrawing1.vml":
			return nil
		case "xl/worksheets/_rels/sheet1.xml.rels":
			return regexp.MustCompile(`<Relationship [^>]*/vmlDrawing"[^>]*>(?:</Relationship>)?`).ReplaceAll(b, nil)
		case "xl/worksheets/sheet1.xml":
			return regexp.MustCompile(`<legacyDrawing [^>]*>(?:</legacyDrawing>)?`).ReplaceAll(b, nil)
		}
		return b
	})
	e, err := OpenEditor(file, false)
	must(t, err)
	must(t, e.SetNote("Sheet1", 9, 2, "Added", "Writer"))
	must(t, e.SetNote("Sheet1", 10, 2, "More", "Writer"))
	must(t, e.SetNote("Other", 3, 4, "Separate", "Someone"))
	must(t, e.Save(false))
	validPackage(t, file)
	wb, err := Read(file)
	must(t, err)
	if n := len(wb.Sheets[0].Notes); n != 4 || len(wb.Sheets[1].Notes) != 1 {
		t.Errorf("got %d notes", n)
	}
}

func TestShapeSpans(t *testing.T) {
	for _, x := range []string{buttonVML + greenBox, "<v:shape/><v:shape></v:shape>", "<v:shape a='b'/><v:shape\n>text<br></v:shape >", "<v:shapetype/><v:shape>unfinished", "<v:shapes><v:shape/>"} {
		for _, tail := range []string{"", buttonVML, greenBox} {
			b := []byte(x + tail)
			want := noteShape.FindAllIndex(b, -1)
			for i, j := range shapeSpans(b) {
				if len(want) == 0 || i != want[0][0] || j != want[0][1] {
					t.Fatalf("unexpected %d:%d in %s", i, j, b)
				}
				want = want[1:]
			}
			if len(want) > 0 {
				t.Fatalf("missed %v in %s", want, b)
			}
		}
	}
}
