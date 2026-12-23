package xlsx

import "testing"

// The swatches Excel's colour menu shows for the theme it came with from 2013
// on, by theme number.
func TestThemeTints(t *testing.T) {
	c := themeColors{scheme: [12]string{"FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"}}
	accent := []string{"0.79998168889431442", "0.59999389629810485", "0.39997558519241921", "-0.249977111117893", "-0.499984740745262"}
	for theme, want := range map[string][]string{
		"4": {"D9E1F2", "B4C6E7", "8EA9DB", "305496", "203764"},
		"5": {"FCE4D6", "F8CBAD", "F4B084", "C65911", "833C0C"},
		"6": {"EDEDED", "DBDBDB", "C9C9C9", "7B7B7B", "525252"},
		"7": {"FFF2CC", "FFE699", "FFD966", "BF8F00", "806000"},
		"8": {"DDEBF7", "BDD7EE", "9BC2E6", "2F75B5", "1F4E78"},
		"9": {"E2EFDA", "C6E0B4", "A9D08E", "548235", "375623"},
		"3": {"D6DCE4", "ACB9CA", "8497B0", "333F4F", "222B35"},
	} {
		for i, w := range want {
			if got := c.hex("", theme, accent[i], ""); got != w {
				t.Errorf("theme %s, tint %s: %s, want %s", theme, accent[i], got, w)
			}
		}
	}
	for _, x := range [][3]string{
		{"0", "-4.9989318521683403E-2", "F2F2F2"}, {"0", "-0.14999847407452621", "D9D9D9"}, {"0", "-0.249977111117893", "BFBFBF"},
		{"0", "-0.34998626667073579", "A6A6A6"}, {"0", "-0.499984740745262", "808080"},
		{"1", "0.499984740745262", "808080"}, {"1", "0.34998626667073579", "595959"}, {"1", "0.249977111117893", "404040"},
		{"1", "0.14999847407452621", "262626"}, {"1", "4.9989318521683403E-2", "0D0D0D"},
		{"2", "-9.9978637043366805E-2", "D0CECE"}, {"2", "-0.249977111117893", "AEAAAA"}, {"2", "-0.499984740745262", "757171"},
		{"2", "-0.749992370372631", "3A3838"}, {"2", "-0.89999084444715716", "161616"},
	} {
		if got := c.hex("", x[0], x[1], ""); got != x[2] {
			t.Errorf("theme %s, tint %s: %s, want %s", x[0], x[1], got, x[2])
		}
	}
}
