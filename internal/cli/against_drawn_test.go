package cli

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// A chart is followed when lines moved it and its data and rows were added at
// the end of these; one that went is named, never its neighbour.
func TestLostDrawn(t *testing.T) {
	chart := func(sheet, where string, series ...string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeatureChart, Sheet: sheet, Where: where, What: "column chart", Type: "column", Series: series}
	}
	shape := func(where, name string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeatureShape, Sheet: "Data", Where: where, What: name}
	}
	table := func(where string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeatureTable, Sheet: "Data", Where: where, What: "Sales", Rule: "Month|Units"}
	}
	fs := func(f ...xlsx.Feature) []xlsx.Feature { return f }
	rows := func(removed, added [][2]int) lineEdit {
		return lineEdit{sheet: "Data", rowsRemoved: removed, rowsAdded: added}
	}
	runs := func(r ...[2]int) [][2]int { return r }
	top := rows(nil, runs([2]int{1, 1}))                             // a row put in above
	both := rows(nil, runs([2]int{1, 1}, [2]int{9, 9}))              // and one added at the end
	column := lineEdit{sheet: "Data", colsAdded: runs([2]int{1, 1})} // a column put in at the left
	units := chart("Data", "E3", "Data!$B$2:$B$7")
	price := chart("Data", "E4", "Data!$C$2:$C$7")
	for _, tt := range []struct {
		name          string
		before, after []xlsx.Feature
		edit          lineEdit
		lost          string // where the lost ones were
	}{
		{"moved and grown", fs(units), fs(chart("Data", "E4", "Data!$B$3:$B$9")), both, ""},
		{"moved and grown, its anchor left", fs(units), fs(chart("Data", "E3", "Data!$B$3:$B$9")), both, ""},
		{"moved and grown, and dragged elsewhere", fs(units), fs(chart("Data", "K20", "Data!$B$3:$B$9")), both, ""},
		{"swapped for one on other data", fs(units), fs(chart("Data", "K20", "Data!$C$3:$C$9")), both, "E3"},
		{"swapped for one that starts elsewhere", fs(units), fs(chart("Data", "K20", "Data!$B$4:$B$9")), both, "E3"},
		{"cut short", fs(units), fs(chart("Data", "K20", "Data!$B$3:$B$7")), both, "E3"},
		{"wider, not longer", fs(units), fs(chart("Data", "K20", "Data!$B$3:$C$8")), top, "E3"},
		{"one series grown by more than the other", fs(chart("Data", "E3", "Data!$B$2:$B$7", "Data!$C$2:$C$7")),
			fs(chart("Data", "K20", "Data!$B$3:$B$9", "Data!$C$3:$C$12")), both, "E3"},
		{"a series fewer", fs(chart("Data", "E3", "Data!$B$2:$B$7", "Data!$C$2:$C$7")), fs(chart("Data", "K20", "Data!$B$3:$B$9")), both, "E3"},

		{"by columns", fs(chart("Data", "E3", "Data!$B$2:$F$2")), fs(chart("Data", "E3", "Data!$C$2:$H$2")), column, ""},
		{"by columns, others", fs(chart("Data", "E3", "Data!$B$2:$F$2")), fs(chart("Data", "K9", "Data!$C$3:$H$3")), column, "E3"},

		{"on another sheet", fs(chart("Charts", "B2", "Data!$B$2:$B$7")), fs(chart("Charts", "B2", "Data!$B$3:$B$9")), both, ""},
		{"on another sheet, gone from there", fs(chart("Charts", "B2", "Data!$B$2:$B$7")), fs(chart("Data", "B2", "Data!$B$3:$B$9")), both, "B2"},

		{"two, both kept", fs(units, price), fs(chart("Data", "E4", "Data!$B$3:$B$9"), chart("Data", "E5", "Data!$C$3:$C$9")), both, ""},
		{"two, both anchors left", fs(units, price), fs(chart("Data", "E3", "Data!$B$3:$B$9"), chart("Data", "E4", "Data!$C$3:$C$9")), both, ""},
		// The second's anchor, left, is where the first would be.
		{"two, the first gone", fs(units, price), fs(chart("Data", "E4", "Data!$C$3:$C$9")), both, "E3"},
		{"two, the second gone", fs(units, price), fs(chart("Data", "E3", "Data!$B$3:$B$9")), both, "E4"},
		// Its neighbour covers the same cells and more, as it would grown.
		{"two on the same cells, the shorter gone", fs(units, chart("Data", "E20", "Data!$B$2:$B$12")),
			fs(chart("Data", "E21", "Data!$B$3:$B$13")), top, "E3"},
		{"one gone, its neighbour moved to its place", fs(units, price), fs(chart("Data", "E3", "Data!$C$2:$C$7")), lineEdit{}, "E3"},
		{"edited where it is", fs(units, price), fs(units, chart("Data", "E4", "Data!$D$2:$D$7")), lineEdit{}, ""},

		{"a row deleted", fs(units, price), fs(chart("Data", "E3", "Data!$B$2:$B$6"), chart("Data", "E4", "Data!$C$2:$C$6")), rows(runs([2]int{2, 2}), nil), ""},
		{"a row deleted, one chart with it", fs(units, price), fs(chart("Data", "E4", "Data!$C$2:$C$6")), rows(runs([2]int{2, 2}), nil), "E3"},
		{"all its data deleted", fs(chart("Data", "E30", "Data!$B$2:$C$2")), fs(chart("Data", "E30", "Data!#REF!")), rows(runs([2]int{2, 2}), nil), "E30"}, // there, but broken

		{"a table grown at its top", fs(table("A1:B7"), units, price), fs(table("A1:B8"), chart("Data", "E3", "Data!$B$2:$B$8"), chart("Data", "E4", "Data!$C$3:$C$8")),
			rows(nil, runs([2]int{2, 2})), ""},
		{"a table grown, the chart gone", fs(table("A1:B7"), units), fs(table("A1:B8"), chart("Data", "K20", "Data!$A$2:$A$8")), rows(nil, runs([2]int{2, 2})), "E3"},

		{"shapes, both anchors left", fs(shape("E3", "One"), shape("E4", "Two")), fs(shape("E3", "One"), shape("E4", "Two")), top, ""},
		{"shapes, the first gone", fs(shape("E3", "One"), shape("E4", "Two")), fs(shape("E4", "Two")), top, "E3"},
		{"shapes, moved with the columns only", fs(shape("E3", "One"), shape("E4", "Two")), fs(shape("F3", "One"), shape("F4", "Two")),
			lineEdit{sheet: "Data", rowsAdded: runs([2]int{1, 1}), colsAdded: runs([2]int{1, 1})}, ""},
	} {
		r := &report{anyLines: true, edits: []lineEdit{tt.edit}}
		var lost []string
		for _, l := range lostFeatures(tt.before, tt.after, nil, nil, r.shiftRef) {
			lost = append(lost, l.Where[strings.Index(l.Where, "!")+1:])
		}
		if got := strings.Join(lost, " "); got != tt.lost {
			t.Errorf("%s: lost %q, want %q", tt.name, got, tt.lost)
		}
	}
}

// A drawing that rows or columns added above or beside left behind is told as
// changed, with where its cells are now; one that went with them, that was put
// elsewhere or that holds still by its own setting is not.
func TestDrawnLeftOver(t *testing.T) {
	at := func(where string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeaturePicture, Sheet: "Data", Where: where, What: "Logo"}
	}
	fixed := func(where string) xlsx.Feature {
		f := at(where)
		f.Fixed = true
		return f
	}
	one := [][2]int{{1, 1}}
	row := lineEdit{sheet: "Data", rowsAdded: one}
	column := lineEdit{sheet: "Data", colsAdded: one}
	both := lineEdit{sheet: "Data", rowsAdded: one, colsAdded: one}
	for _, tt := range []struct {
		name          string
		before, after xlsx.Feature
		edit          lineEdit
		cells         string // where its cells are, when that is told
	}{
		{"left, a row above", at("E3"), at("E3"), row, "E4"},
		{"left, a column beside", at("E3"), at("E3"), column, "F3"},
		{"left, a row deleted", at("E3"), at("E3"), lineEdit{sheet: "Data", rowsRemoved: one}, "E2"},
		{"moved with the rows only", at("E3"), at("E4"), both, "F4"},
		{"moved with the columns only", at("E3"), at("F3"), both, "F4"},
		{"moved with its cells", at("E3"), at("F4"), both, ""},
		{"put elsewhere", at("E3"), at("K20"), row, ""},
		{"rows added below", at("E3"), at("E3"), lineEdit{sheet: "Data", rowsAdded: [][2]int{{9, 9}}}, ""},
		{"its own row deleted", at("E3"), at("E3"), lineEdit{sheet: "Data", rowsRemoved: [][2]int{{3, 3}}}, ""},
		{"holds still", fixed("E3"), fixed("E3"), row, ""},
		{"no cell of its own", fixed(""), fixed(""), row, ""},
	} {
		r := &report{anyLines: true, edits: []lineEdit{tt.edit}}
		lost, changed := compareFeatures([]xlsx.Feature{tt.before}, []xlsx.Feature{tt.after}, nil, nil, r.shiftRef)
		if len(lost) != 0 {
			t.Errorf("%s: lost %+v", tt.name, lost)
		}
		got := ""
		if len(changed) == 1 {
			got = changed[0].After[strings.LastIndex(changed[0].After, " ")+1:]
		}
		if got != tt.cells || len(changed) > 1 {
			t.Errorf("%s: changed %+v, want its cells at %q", tt.name, changed, tt.cells)
		}
	}
}

// A rule on cells that grew at their end, reading these cells: the same rule.
// One reading others is not.
func TestRuleGrown(t *testing.T) {
	cond := func(where, rule string) xlsx.Feature {
		return xlsx.Feature{Kind: xlsx.FeatureCond, Sheet: "Data", Where: where, What: "formula rule", Type: "expression", Rule: rule}
	}
	old := cond("B2:B7", "B2>AVERAGE($B$2:$B$7)")
	added := func(at ...[2]int) *report {
		return &report{anyLines: true, edits: []lineEdit{{sheet: "Data", rowsAdded: at}}}
	}
	for _, tt := range []struct {
		name string
		now  xlsx.Feature
		r    *report
		lost int
	}{
		{"a row at the end", cond("B2:B8", "B2>AVERAGE($B$2:$B$8)"), added([2]int{8, 8}), 0},
		{"and one above", cond("B3:B9", "B3>AVERAGE($B$3:$B$9)"), added([2]int{1, 1}, [2]int{9, 9}), 0},
		{"reading another column", cond("B2:B8", "B2>AVERAGE($C$2:$C$8)"), added([2]int{8, 8}), 1},
		{"testing another cell", cond("B2:B8", "C2>AVERAGE($B$2:$B$8)"), added([2]int{8, 8}), 1},
		{"on other cells", cond("C2:C8", "B2>AVERAGE($B$2:$B$8)"), added([2]int{8, 8}), 1},
		{"cut short", cond("B2:B8", "B2>AVERAGE($B$2:$B$5)"), added([2]int{8, 8}), 1},
	} {
		if got := lostFeatures([]xlsx.Feature{old}, []xlsx.Feature{tt.now}, nil, nil, tt.r.shiftRef); len(got) != tt.lost {
			t.Errorf("%s: lost %+v, want %d", tt.name, got, tt.lost)
		}
	}
}
