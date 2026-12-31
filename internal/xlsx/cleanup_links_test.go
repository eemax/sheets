package xlsx

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// One address and one author's last note go with the row. Other notes by
// the same person must keep their author, even after the numbers change.
func TestCleanLinksAndNotes(t *testing.T) {
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		const sheet = "Sheet1"
		f := excelize.NewFile()
		for row, author := range []string{"Former", "Bee", "Kay", "Bee"} {
			cell := grid.CellName(row+2, 1)
			must(t, f.SetCellStr(sheet, cell, "label"))
			must(t, f.AddComment(sheet, excelize.Comment{Cell: cell, Author: author, Text: "remark"}))
		}
		must(t, f.SetCellHyperLink(sheet, "A2", "https://example.org/removed", "External"))
		must(t, f.SetCellHyperLink(sheet, "A4", "https://example.org/kept", "External"))
		must(t, f.SaveAs(file))
		must(t, f.Close())

		check := func(authors []string, gone ...string) {
			t.Helper()
			data, err := os.ReadFile(file)
			must(t, err)
			ps, err := parts(data)
			must(t, err)
			for name, b := range ps {
				for _, word := range gone {
					if bytes.Contains(b, []byte(word)) {
						t.Errorf("%s still contains %q", name, word)
					}
				}
			}
			wb, err := ReadBytes(data)
			must(t, err)
			s := wb.Sheet(sheet)
			if len(s.Links) != 1 || s.Links[0].Row != 3 || s.Links[0].URL != "https://example.org/kept" {
				t.Fatalf("links after save: %+v", s.Links)
			}
			if len(s.Notes) != len(authors) {
				t.Fatalf("notes after save: %+v", s.Notes)
			}
			for i, a := range authors {
				if s.Notes[i].Author != a {
					t.Errorf("note %d: %+v, want author %q", i, s.Notes[i], a)
				}
			}
		}
		e := open(file)
		must(t, e.DeleteRows(sheet, 2, 2))
		must(t, e.Save(false))
		if a, ok := e.(*Auto); ok && !a.Streaming() {
			t.Fatal("row deletion did not stream")
		}
		check([]string{"Bee", "Kay", "Bee"}, "Former", "/removed")
		e = open(file)
		must(t, e.SetNote(sheet, 3, 1, "changed", "Eve"))
		must(t, e.SetNote(sheet, 2, 1, "", ""))
		must(t, e.Save(false))
		check([]string{"Eve", "Bee"}, "Former", "Kay", "/removed")
		e = open(file)
		must(t, e.SetNote(sheet, 3, 1, "", ""))
		must(t, e.SetNote(sheet, 4, 1, "", ""))
		must(t, e.Save(false))
		check(nil, "Former", "Kay", "Bee", "Eve", "/removed")
	})
}

// A save of a file from another writer collects old targets, but not a
// relationship named twice, one named by an extension, or an implicit one.
func TestCleanLinkOwners(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetCellStr("Sheet1", "A1", "label"))
	must(t, f.SetCellHyperLink("Sheet1", "A1", "https://example.org/old", "External"))
	buf, err := f.WriteToBuffer()
	must(t, err)
	const sheet = "xl/worksheets/sheet1.xml"
	const rels = "xl/worksheets/_rels/sheet1.xml.rels"
	data := patchZip(t, buf.Bytes(), rels, func(string) string {
		return `<Relationships xmlns="` + relsNS + `">
<Relationship Id="old" Type="` + docRelNS + `/hyperlink" TargetMode="External" Target="https://example.org/old"/>
<Relationship Id="duo" Type="` + docRelNS + `/hyperlink" TargetMode="External" Target="https://example.org/duo"/>
<Relationship Id="ext" Type="` + docRelNS + `/hyperlink" TargetMode="External" Target="https://example.org/ext"/>
<Relationship Id="extra" Type="urn:other" TargetMode="External" Target="https://example.org/other"/>
</Relationships>`
	})
	data = patchZip(t, data, sheet, func(string) string {
		return `<worksheet xmlns:q="` + docRelNS + `"><sheetData/><!--other writer-->
<hyperlinks><hyperlink ref="A1" q:id='duo'/><hyperlink ref="A2" q:id="duo"/></hyperlinks>
<extLst><ext q:id="ex&#116;"/></extLst></worksheet>`
	})
	same, _, err := Guard(data, data)
	must(t, err)
	if !bytes.Equal(data, same) {
		t.Fatal("opening alone changed the file")
	}
	after, _, err := Guard(nil, data)
	must(t, err)
	got := partOf(t, after, rels)
	if strings.Contains(got, "/old") || !strings.Contains(got, "/duo") || !strings.Contains(got, "/ext") || !strings.Contains(got, "/other") {
		t.Errorf("relationships: %s", got)
	}
	again, _, err := Guard(nil, after)
	must(t, err)
	if !bytes.Equal(again, after) {
		t.Error("second cleanup changed the file")
	}
}

func TestCleanLinkOnUnrelatedEdit(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetCellHyperLink("Sheet1", "A1", "https://example.org/old", "External"))
	buf, err := f.WriteToBuffer()
	must(t, err)
	data := patchZip(t, buf.Bytes(), "xl/worksheets/sheet1.xml", func(s string) string {
		return element("hyperlinks").ReplaceAllString(s, "")
	})
	bothEditors(t, func(t *testing.T) {
		edited := editedBy(t, data, func(e fixEditor) error { return e.Set("Sheet1", 1, 1, input.Parse("1", false)) })
		after, _, err := Guard(data, edited)
		must(t, err)
		if strings.Contains(partOf(t, after, "xl/worksheets/_rels/sheet1.xml.rels"), "/old") {
			t.Fatal("unused target survived an unrelated edit")
		}
	})
}

// The lists can have prefixes. A note can carry other authors' names in
// an extension, and the note text can be in runs; only the index changes.
func TestCleanAuthorsPreservesNote(t *testing.T) {
	const old = `<x:author>old</x:author>`
	const id = `authorId = '&#49;'`
	const raw = `<x:comments xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<x:authors><!--keep-->` + old + `<x:author>A &amp; B</x:author><x:author/></x:authors>
<x:commentList><x:comment ref='B2' ` + id + `>
<x:text><x:r><x:t xml:space="preserve"> kept </x:t></x:r></x:text>
</x:comment></x:commentList><x:extLst><x:ext><x:author>other</x:author></x:ext></x:extLst></x:comments>`
	b, err := cleanAuthors([]byte(raw))
	must(t, err)
	want := strings.NewReplacer(old, "", "<x:author/>", "", id, "authorId = '0'").Replace(raw)
	if string(b) != want {
		t.Errorf("notes: %s", b)
	}
	unmodified, err := cleanAuthors(b)
	must(t, err)
	if unmodified != nil {
		t.Error("rewrote a note with no unused authors")
	}
}

func TestCleanLinksUsesPendingParts(t *testing.T) {
	const sheet = "xl/worksheets/sheet1.xml"
	const notes = "xl/comments/comment1.xml"
	o := &opening{p: &pkg{}, sheets: map[string]string{"Sheet1": sheet}}
	parts := map[string][]byte{
		sheet:         []byte("<"), // a scan of a sheet with no hyperlinks would fail
		relsOf(sheet): []byte(`<Relationships><Relationship Id="n" Type="` + docRelNS + `/comments" Target="/xl/comments/Comment1.xml"/></Relationships>`),
		notes:         []byte(`<comments><authors><author>old</author></authors><commentList/></comments>`),
	}
	must(t, o.cleanLinks(parts))
	if string(parts[notes]) != `<comments><authors></authors><commentList/></comments>` {
		t.Fatalf("notes: %s", parts[notes])
	}
	parts[notes] = nil
	must(t, o.cleanLinks(parts))
	if parts[notes] != nil {
		t.Fatal("brought back a deleted part")
	}
}
