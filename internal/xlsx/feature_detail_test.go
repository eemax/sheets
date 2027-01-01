package xlsx

import "testing"

func TestRuleFontDefaults(t *testing.T) {
	// An inline differential format in an extension uses the same
	// defaults as one referenced by dxfId in styles.xml.
	detail := func(font string) string {
		return ruleDetail(nil, "<x14:dxf><x:font>"+font+"</x:font></x14:dxf>", nil)
	}
	for _, pair := range [][2]string{
		{"<b/><strike/><i/>", `<i val="true"/><b val="1"/><strike val="1"/>`},
		{"<u/>", `<u val="single"/>`},
		{`<b val="0"/>`, `<b val="false"/>`},
	} {
		if detail(pair[0]) != detail(pair[1]) {
			t.Errorf("same font reported changed: %v", pair)
		}
	}
	seen := map[string]string{}
	for _, font := range []string{"", "<b/>", `<b val="0"/>`, "<i/>", "<strike/>", "<u/>", `<u val="double"/>`, `<sz val="1"/>`, `<sz val="2"/>`} {
		key := detail(font)
		if was, ok := seen[key]; ok {
			t.Errorf("missed a change from %q to %q", was, font)
		}
		seen[key] = font
	}
}
