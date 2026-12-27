package cli

import (
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

func TestShortenedRule(t *testing.T) {
	for _, kind := range []string{xlsx.FeatureCond, xlsx.FeatureValidation} {
		typ := map[string]string{xlsx.FeatureCond: "expression", xlsx.FeatureValidation: "custom"}[kind]
		before := xlsx.Feature{Sheet: "Orders", Kind: kind, Type: typ, Where: "C3:F9", Rule: `AND(C$1<>"C3",$B3>0)`}
		for _, tc := range []struct {
			where, rule string
			kept        bool
		}{
			{"E5:F9", `AND(E$1<>"C3",$B5>0)`, true},
			{"C5:F9 E3:F4", `AND(C$1<>"C3",$B5>0)`, kind == xlsx.FeatureValidation},
			{"E5:F9", `AND(E$1<>"C3",$B6>0)`, false},
			{"E5:F9", `AND(E$1<>"C3",$B$5>0)`, false},
			{"E5:F9", `AND(E$1<>"E5",$B5>0)`, false},
			{"H5:I9", `AND(H$1<>"C3",$B5>0)`, false},
		} {
			after := before
			after.Where, after.Rule = tc.where, tc.rule
			lost, changed := compareFeatures([]xlsx.Feature{before}, []xlsx.Feature{after}, nil, nil, nil)
			if tc.kept {
				if len(lost) != 0 || len(changed) != 1 || changed[0].Before != "on "+before.Where || changed[0].After != "on "+after.Where {
					t.Errorf("%s %+v: want coverage changed; lost %+v, changed %+v", kind, tc, lost, changed)
				}
			} else if len(lost) != 1 || len(changed) != 0 {
				t.Errorf("%s %+v: want lost; lost %+v, changed %+v", kind, tc, lost, changed)
			}
		}
	}
}
