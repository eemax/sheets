package cli

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

func TestFeaturesInSortedRows(t *testing.T) {
	s := session{went: []xlsx.Went{{LineOp: xlsx.LineOp{Sheet: "Data", Src: grid.Range{R1: 2, C1: 1, R2: 3, C2: 4}}, Sorted: true, Rows: []int{1, 0}}}}
	for _, kind := range []string{xlsx.FeatureNote, xlsx.FeaturePicture, xlsx.FeatureShape, xlsx.FeatureCellPicture, xlsx.FeatureControl, xlsx.FeatureLink, xlsx.FeatureSparkline} {
		f := xlsx.Feature{Sheet: "Data", Where: "B2", Kind: kind, What: "one"}
		old := []xlsx.Feature{f}
		s.sortedFeatures(old)
		if lost, changed := compareFeatures(old, []xlsx.Feature{f}, nil, nil, nil); len(lost)+len(changed) != 1 {
			t.Errorf("%s left behind went unreported", kind)
		}
		f.Where = "B3"
		if lost, changed := compareFeatures(old, []xlsx.Feature{f}, nil, nil, nil); len(lost)+len(changed) != 0 {
			t.Errorf("%s followed but reported lost %v changed %v", kind, lost, changed)
		}
	}
}
