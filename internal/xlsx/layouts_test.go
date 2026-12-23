package xlsx

import (
	"os"
	"reflect"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// The layouts kept with a workbook in the cache are those read off the file.
func TestLayoutsKept(t *testing.T) {
	for _, book := range []string{styledBook(t), "testdata/edits/tablecols.xlsx", "testdata/reach.xlsx"} {
		data, err := os.ReadFile(book)
		must(t, err)
		_, lays, _, err := parse(data)
		must(t, err)
		b, err := encodeLayouts(true, lays)
		must(t, err)
		pending, kept, rest, ok := cutLayouts(append(b, "cells"...))
		if !ok || !pending || string(rest) != "cells" {
			t.Fatalf("%s: cut to %v %q %v", book, pending, rest, ok)
		}
		got := decodeLayouts(kept)
		for name, want := range lays {
			w := *want
			w.links = nil // only while reading
			if len(w.spills) == 0 {
				w.spills = map[[2]int]grid.Range{}
			}
			if g := got[name]; g == nil || !reflect.DeepEqual(*g, w) {
				t.Errorf("%s %s: kept %+v, read %+v", book, name, g, w)
			}
		}
	}
	for _, b := range []string{"", "\x00", "\x01\xff\xff\x03", "\x00\x05ab"} {
		if _, _, _, ok := cutLayouts([]byte(b)); ok {
			t.Errorf("cut %q", b)
		}
	}
	if decodeLayouts([]byte("damaged")) != nil {
		t.Error("read damaged layouts")
	}
}

func TestWithDimension(t *testing.T) {
	r := grid.Range{R1: 1, C1: 1, R2: 9, C2: 3}
	const d = `<dimension ref="A1:C9"></dimension>`
	for was, want := range map[string]string{
		`<worksheet x="y"><dimension ref="A1"/><sheetViews/><sheetData/></worksheet>`:                `<worksheet x="y">` + d + `<sheetViews/><sheetData/></worksheet>`,
		`<worksheet><sheetPr><a/></sheetPr><dimension ref="A1"></dimension><sheetData/></worksheet>`: `<worksheet><sheetPr><a/></sheetPr>` + d + `<sheetData/></worksheet>`,
		`<worksheet><sheetPr codeName="S"/><cols/><sheetData/></worksheet>`:                          `<worksheet><sheetPr codeName="S"/>` + d + `<cols/><sheetData/></worksheet>`,
		`<worksheet><sheetPr><a/></sheetPr><sheetData/></worksheet>`:                                 `<worksheet><sheetPr><a/></sheetPr>` + d + `<sheetData/></worksheet>`,
		`<worksheet><sheetData/></worksheet>`:                                                        `<worksheet>` + d + `<sheetData/></worksheet>`,
		`<chartsheet/>`:                                                                              `<chartsheet/>`,
	} {
		if got := string(withDimension([]byte(was), r)); got != want {
			t.Errorf("got  %s\nwant %s", got, want)
		}
	}
}
