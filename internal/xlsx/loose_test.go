package xlsx

import (
	"bytes"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A file written loose and put together is, to the byte, the one written at
// once; and it reads as that one does.
func TestLoose(t *testing.T) {
	kept := 0
	left := 0
	for name, data := range fixtures(t) {
		if left++; left%raceSlow != 0 {
			continue
		}
		wb, err := ReadBytes(data)
		if err != nil {
			continue
		}
		sheet := wb.Sheets[0].Name
		v := input.Value{Kind: grid.Text, Text: "x"}
		streamed := func(loose bool) []byte {
			s, err := openStream(name, data)
			if err != nil || s.prefixed() || s.Set(sheet, 3, 2, v) != nil {
				return nil
			}
			s.loose = loose
			out, err := s.Render()
			if err != nil {
				return nil
			}
			return out
		}
		full := func(loose bool) []byte {
			e, err := OpenEditorData(name, data)
			if err != nil || e.Set(sheet, 3, 2, v) != nil {
				return nil
			}
			defer e.Close()
			e.loose = loose
			out, err := e.Render()
			if err != nil {
				return nil
			}
			return out
		}
		for i, made := range []func(bool) []byte{streamed, full} {
			whole, loose := made(false), made(true)
			if whole == nil && loose == nil {
				continue
			}
			if isLoose(whole) || !isLoose(loose) {
				t.Errorf("%s, %d: loose %v and %v", name, i, isLoose(whole), isLoose(loose))
				continue
			}
			got, err := tight(loose)
			if err != nil {
				t.Errorf("%s, %d: %v", name, i, err)
				continue
			}
			// excelize writes the parts it passes on in no fixed order.
			for range 40 {
				if i == 0 || bytes.Equal(got, whole) {
					break
				}
				whole = made(false)
			}
			if bytes.Equal(got, whole) {
				kept++
			} else if i == 0 || len(got) != len(whole) {
				t.Errorf("%s, %d: put together it is another file (%d bytes, not %d)", name, i, len(got), len(whole))
			}
		}
	}
	if t.Logf("%d the same", kept); kept*raceSlow < 150 {
		t.Error("too few to tell")
	}
}
