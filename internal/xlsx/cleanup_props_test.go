package xlsx

import (
	"fmt"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// As in a workbook made by XlsxWriter, the print settings each have a
// title of their own, with the sheet's name but without the _xlnm. prefix.
func TestDocumentTitlesFollowNames(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetSheetName("Sheet1", "Plan"))
	_, err := f.NewSheet("Data")
	must(t, err)
	for _, n := range []excelize.DefinedName{
		{Name: "Price", RefersTo: "Data!$A$1"},
		{Name: "Data", RefersTo: "Data!$A$3"},
		{Name: "Cost", Scope: "Plan", RefersTo: "Data!$A$2"},
		{Name: "_xlnm.Print_Area", Scope: "Plan", RefersTo: "Plan!$A$1:$B$5"},
		{Name: "_xlnm.Print_Titles", Scope: "Plan", RefersTo: "Plan!$1:$1"},
		{Name: "_xlnm.Print_Area", Scope: "Data", RefersTo: "Data!$C$1:$D$3"},
	} {
		must(t, f.SetDefinedName(&n))
	}
	buf, err := f.WriteToBuffer()
	must(t, err)

	// A group after the named ranges checks that both counts and positions
	// survive. Its title is also a defined name, but must not follow it.
	props := func(sheets, names []string) string {
		var groups, titles strings.Builder
		list := func(label string, items []string) {
			fmt.Fprintf(&groups, "<v:variant><v:lpstr>%s</v:lpstr></v:variant><v:variant><v:i4>%d</v:i4></v:variant>", label, len(items))
			for _, item := range items {
				fmt.Fprintf(&titles, "<v:lpstr>%s</v:lpstr>", item)
			}
		}
		list("Worksheets", sheets)
		if len(names) > 0 {
			list("Named Ranges", names)
		}
		list("Charts", []string{"Price"})
		return fmt.Sprintf(`<Properties xmlns:v="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><v:vector size="%d" baseType="variant">%s</v:vector></HeadingPairs><TitlesOfParts><v:vector size="%d" baseType="lpstr">%s</v:vector></TitlesOfParts></Properties>`, strings.Count(groups.String(), "<v:variant>"), groups.String(), len(sheets)+len(names)+1, titles.String())
	}
	sheets := []string{"Plan", "Data"}
	names := []string{"Price", "Plan!Cost", "Plan!Print_Area", "Plan!Print_Titles", "Data!Print_Area"}
	data := patchZip(t, buf.Bytes(), appPart, func(string) string { return props(sheets, names) })
	// An inherited print title that no longer belongs to any sheet
	// is stale even without an earlier file to compare against.
	stale := patchZip(t, data, appPart, func(string) string {
		return props(sheets, append(names, "Lost!Print_Area"))
	})
	clean, _, err := Guard(nil, stale)
	must(t, err)
	o, err := openPackage(clean)
	must(t, err)
	got, err := o.p.raw(appPart)
	must(t, err)
	if !strings.HasSuffix(string(got), props(sheets, names)) {
		t.Errorf("cleaned titles: %s", got)
	}

	type edits interface {
		DeleteName(name, sheet string) (NameChange, error)
		RenameName(name, sheet, to string) (NameChange, error)
		RenameSheet(from, to string) error
		DeleteSheet(name string) error
		DeleteRows(sheet string, from, to int) error
	}
	bothEditors(t, func(t *testing.T) {
		check := func(in []byte, edit func(edits) error, want string) []byte {
			t.Helper()
			after := editedBy(t, in, func(e fixEditor) error { return edit(e.(edits)) })
			out, _, err := Guard(in, after)
			must(t, err)
			o, err := openPackage(out)
			must(t, err)
			got, err := o.p.raw(appPart)
			must(t, err)
			root, err := readNode(got)
			must(t, err)
			expected, err := readNode([]byte(want))
			must(t, err)
			if root.String() != expected.String() {
				t.Errorf("got %s, want %s", root, expected)
			}
			return out
		}
		check(data, func(e edits) error {
			_, err := e.DeleteName("Price", "")
			return err
		}, props(sheets, names[1:]))
		check(data, func(e edits) error {
			_, err := e.RenameName("Price", "", "Rate")
			return err
		}, props(sheets, append([]string{"Rate"}, names[1:]...)))
		check(data, func(e edits) error {
			return e.DeleteSheet("Plan")
		}, props([]string{"Data"}, []string{"Price", "Data!Print_Area"}))
		check(data, func(e edits) error {
			return e.DeleteRows("Plan", 1, 5)
		}, props(sheets, []string{"Price", "Plan!Cost", "Data!Print_Area"}))
		// A localized list that includes only one of the names loses
		// its heading pair too when its last title goes.
		local := patchZip(t, data, appPart, func(string) string {
			return strings.Replace(props(sheets, []string{"Data"}), "Named Ranges", "Namn", 1)
		})
		check(local, func(e edits) error {
			_, err := e.DeleteName("Data", "")
			return err
		}, props(sheets, nil))
		out := check(data, func(e edits) error {
			return e.RenameSheet("Plan", "May's plan")
		}, props([]string{"May's plan", "Data"}, []string{"Price", "'May''s plan'!Cost", "'May''s plan'!Print_Area", "'May''s plan'!Print_Titles", "Data!Print_Area"}))
		check(out, func(e edits) error {
			_, err := e.RenameName("Cost", "May's plan", "LocalCost")
			return err
		}, props([]string{"May's plan", "Data"}, []string{"Price", "'May''s plan'!LocalCost", "'May''s plan'!Print_Area", "'May''s plan'!Print_Titles", "Data!Print_Area"}))
	})
}
