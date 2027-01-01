package cli

import (
	"maps"
	"regexp"
	"slices"
	"strings"
	"testing"
)

// Start with XlsxWriter's vm -> futureMetadata -> rich value chain.
// Substitute two results of IMAGE, with no embedded pictures at all.
func TestEditBesideImageFormula(t *testing.T) {
	parts, order := partsOf(t, mustRead(t, pictureBook))
	const sheet = "xl/worksheets/sheet1.xml"
	const shape = "xl/richData/rdrichvaluestructure.xml"
	const values = "xl/richData/rdrichvalue.xml"
	parts[sheet] = strings.ReplaceAll(parts[sheet], "<v>#VALUE!</v>", `<f>_xlfn.IMAGE("https://example.org/photo.png")</f><v>#VALUE!</v>`)
	parts[shape] = strings.NewReplacer("_localImage", "_webimage", "_rvRel:LocalImageIdentifier", "WebImageIdentifier").Replace(parts[shape])
	for _, name := range []string{"xl/_rels/workbook.xml.rels", "[Content_Types].xml"} {
		parts[name] = regexp.MustCompile(`<[^<>]*richValueRel\.xml"[^<>]*>`).ReplaceAllString(parts[name], "")
	}
	order = slices.DeleteFunc(order, func(name string) bool {
		return strings.Contains(name, "richValueRel.xml") || strings.HasPrefix(name, "xl/media/")
	})
	bothEditors(t, zipOf(t, parts, order), [][]string{{"set", "BOOK", "D!D9", "1"}}, func(t *testing.T, said string, got map[string]string) {
		if strings.Count(got[sheet], "IMAGE(") != 2 || !strings.Contains(got[sheet], `r="D9"`) || got[values] != parts[values] || strings.Contains(said, "bytes may remain") {
			t.Errorf("unrelated edit changed IMAGE data: %s\n%s\n%s", said, got[sheet], got[values])
		}
	})
}

// An unfamiliar value can have pointers into the picture lists. Don't
// renumber them, even when a picture had no owner before the edit.
func TestEditBesideLinkedData(t *testing.T) {
	const sheet = "xl/worksheets/sheet1.xml"
	const shape = "xl/richData/rdrichvaluestructure.xml"
	const values = "xl/richData/rdrichvalue.xml"
	for _, c := range []struct {
		name   string
		orphan bool
		cmd    []string
		warn   bool
	}{
		{"live", false, []string{"set", "BOOK", "D!D9", "1"}, false},
		{"already unused", true, []string{"set", "BOOK", "D!D9", "1"}, false},
		{"cleared", false, []string{"clear", "BOOK", "D!A2"}, true},
	} {
		t.Run(c.name, func(t *testing.T) {
			parts, order := partsOf(t, mustRead(t, pictureBook))
			parts[shape] = strings.NewReplacer(`count="1"`, `count="2"`, "</rvStructures>", `<s t="_entity"><k n="Name" t="s"/></s></rvStructures>`).Replace(parts[shape])
			parts[values] = strings.Replace(parts[values], `<rv s="0"><v>1</v><v>5</v><v>Blue</v></rv>`, `<rv s="1"><v>Example</v></rv>`, 1)
			if c.orphan {
				parts[sheet] = strings.Replace(parts[sheet], `<c r="A2" t="e" vm="1"><v>#VALUE!</v></c>`, "", 1)
			}
			bothEditors(t, zipOf(t, parts, order), [][]string{c.cmd}, func(t *testing.T, said string, got map[string]string) {
				if strings.Contains(said, "bytes may remain") != c.warn {
					t.Errorf("want picture warning %t: %s", c.warn, said)
				}
				if !strings.Contains(got[sheet], `vm="2"`) || strings.Contains(got[sheet], `vm="1"`) != (!c.warn && !c.orphan) {
					t.Errorf("wrong metadata pointers: %s", got[sheet])
				}
				for _, name := range []string{values, shape, "xl/metadata.xml", "xl/richData/richValueRel.xml", "xl/media/image1.png"} {
					if got[name] != parts[name] {
						t.Errorf("changed %s", name)
					}
				}
			})
		})
	}
}

func TestDeletedFloatingPicture(t *testing.T) {
	const drawing = "xl/drawings/drawing1.xml"
	const rels = "xl/drawings/_rels/drawing1.xml.rels"
	const media = "xl/media/image2.png"
	before, order := partsOf(t, objectBook(t))
	// Only objects set to move *and size* with cells go with a deleted row.
	before[drawing] = strings.Replace(before[drawing], ` editAs="oneCell"`, "", 1)
	if before[media] == "" || !strings.Contains(before[rels], "image2.png") {
		t.Fatal("fixture lacks a picture on the third row")
	}
	for _, owner := range []string{"none", "copy", "other relationship"} {
		t.Run(owner, func(t *testing.T) {
			parts := maps.Clone(before)
			cmds := [][]string{{"rows", "delete", "BOOK", "Data!3"}}
			switch owner {
			case "copy":
				cmds = append([][]string{{"copy", "BOOK", "Data!C3", "Data!C8"}}, cmds...)
			case "other relationship":
				parts[rels] = strings.Replace(before[rels], "image1.png", "image2.png", 1)
			}
			bothEditors(t, zipOf(t, parts, order), cmds, func(t *testing.T, said string, got map[string]string) {
				want := 1
				if owner == "none" {
					want = 0
				}
				if strings.Contains(got[drawing], "Blue") != (owner == "copy") || strings.Count(got[rels], "image2.png") != want || (got[media] != "") != (want > 0) {
					t.Errorf("wrong picture left: %s\n%s", said, got[rels])
				}
				for name, raw := range before {
					if strings.HasPrefix(name, "xl/media/") && (name != media || want > 0) && got[name] != raw {
						t.Errorf("lost a live or unrelated picture: %s", name)
					}
				}
			})
		})
	}
}
