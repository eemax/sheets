package cli

import (
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// More new rows like a header than are listed are counted.
func TestHeaderRowsCounted(t *testing.T) {
	var looks []xlsx.NewLook
	for i := range 9 {
		looks = append(looks, xlsx.NewLook{Sheet: "S", Row: 10*i + 2, Header: true, From: 10*i + 1})
	}
	f := groupLooks(looks, map[string]int{"s": 0}, "b.xlsx", changeListed)
	if len(f.HeaderRows) != changeListed || f.MoreHeaderRows != 9-changeListed {
		t.Errorf("%d listed, %d more", len(f.HeaderRows), f.MoreHeaderRows)
	}
}
