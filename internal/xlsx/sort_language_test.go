package xlsx

import (
	"math/rand/v2"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The order of each language's words, as macOS gives it, which Excel on the Mac goes by
// (NSString compare, without case and width): where two texts tie there they do here, and
// are not both in a list.
var alphabetical = map[string]string{
	"en": "A Å Ä aa Aalborg ab Æ Århus az D E É Ea Eb Ez F Ö Ø Tz u Ü ux V va vc W wb Y ya yb Z",
	"sv": "A aa Aalborg ab az D E É Ea Eb Ez F Tz u ux V va vc W wb Y Ü ya yb Z Å Århus Ä Æ Ö Ø",
	"da": "A ab az D E É Ea Eb Ez F Tz u ux V va vc W wb Y Ü ya yb Z Æ Ä Ø Ö Å Aalborg Århus",
	"nb": "A ab az D E É Ea Eb Ez F Tz u ux V va vc W wb Y Ü ya yb Z Æ Ä Ø Ö Å aa Aalborg Århus",
}

func TestSortLanguages(t *testing.T) {
	for lang, list := range alphabetical {
		// Numbers first, then the words, then TRUE; a blank stands last.
		want := slices.Concat([]string{"2", "10"}, strings.Fields(list), []string{"TRUE", ""})
		for round := range 4 {
			mixed := slices.Clone(want)
			rand.New(rand.NewPCG(uint64(round), 5)).Shuffle(len(mixed), func(a, b int) { mixed[a], mixed[b] = mixed[b], mixed[a] })
			p := filepath.Join(t.TempDir(), "words.xlsx")
			e, err := OpenEditor(p, true)
			must(t, err)
			sheet, _, err := e.EnsureSheet("S")
			must(t, err)
			for i, w := range mixed {
				must(t, e.Set(sheet, i+1, 1, input.Parse(w, false)))
				must(t, e.Set(sheet, i+1, 2, input.Parse("r"+w, true)))
			}
			must(t, e.Save(false))
			must(t, e.Close())
			data, err := os.ReadFile(p)
			must(t, err)
			full, stream, ok := sortedBy(t, data, sheet, grid.Range{R1: 1, C1: 1, R2: len(mixed), C2: 2}, []SortKey{{Col: 1, Language: lang}})
			if !ok {
				t.Fatalf("%s: not streamed", lang)
			}
			for name, file := range map[string]string{"full": full, "stream": stream} {
				data, err := os.ReadFile(file)
				must(t, err)
				wb, err := ReadBytes(data)
				must(t, err)
				var got []string
				for i := range mixed {
					beside := wb.Sheet(sheet).At(i+1, 2).Text[1:]
					if c := wb.Sheet(sheet).At(i+1, 1); c == nil && beside != "" || c != nil && c.Kind == grid.Text && c.Text != beside {
						t.Fatalf("%s, %s: row %d came apart: %v beside %q", lang, name, i+1, c, beside)
					}
					got = append(got, beside)
				}
				if !slices.Equal(got, want) {
					t.Errorf("%s, %s:\n got %s\nwant %s", lang, name, strings.Join(got, " "), strings.Join(want, " "))
				}
			}
		}
	}
}

func TestSortLanguage(t *testing.T) {
	for word, want := range map[string]string{"": "", "sv": "sv", "SV": "sv", "sv-SE": "sv", "sv_FI": "sv", "no": "nb", "nn-NO": "nb", "nb": "nb", "da-DK": "da", "en-GB": "en"} {
		if got, err := SortLanguage(word); err != nil || got != want {
			t.Errorf("%q is %q, %v", word, got, err)
		}
	}
	for _, word := range []string{"de", "svenska", "-", " ", "s", "xx-sv"} {
		if got, err := SortLanguage(word); err == nil {
			t.Errorf("%q is taken for %q", word, got)
		}
	}
}
