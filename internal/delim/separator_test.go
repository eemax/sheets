package delim

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestExcelSeparator(t *testing.T) {
	for _, directive := range []string{"sep=;\n", "SeP=|\r\n", "sep=,\r", "SEP=\t\n", "sep=§\r\n"} {
		sep := strings.TrimRight(directive[4:], "\r\n")
		body := strings.ReplaceAll("Key;Cost\r\nA;12\nB;10", ";", sep)
		for _, encoding := range []string{"utf-8", "utf-16le", "utf-16be", "windows-1252"} {
			d := Dialect{Encoding: encoding, BOM: encoding != "windows-1252"}
			encode := func(text string) string {
				b, err := d.bytes([]byte(text))
				if err != nil {
					t.Fatal(err)
				}
				return string(b)
			}
			f, err := Parse([]byte(encode(directive+body)), "data.csv")
			if err != nil {
				t.Fatal(err)
			}
			if f.Len() != 3 || string(f.Dialect.Comma) != sep || f.Row(0)[0] != "Key" || f.Row(1)[1] != "12" || len(f.Told()) > 0 {
				t.Fatalf("%s %q: %+v, %q", encoding, directive, f.Dialect, f.Row(0))
			}
			got := encodeSame(t, f, func(s *grid.Sheet) {
				s.Set(2, 2, grid.Cell{Kind: grid.Number, Num: 33})
			})
			want := encode(directive + strings.Replace(body, "12", "33", 1))
			if got != want {
				t.Errorf("%s %q: got %q want %q", encoding, directive, got, want)
			}
			back, err := ParseAs([]byte(got), "data.csv", &f.Dialect)
			if err != nil || back.Len() != 3 || back.Row(1)[1] != "33" {
				t.Fatalf("%s %q: read back %+v (%v)", encoding, directive, back, err)
			}
		}
	}
}

func TestExcelSeparatorOnly(t *testing.T) {
	for _, directive := range []string{"sep=;", "sep=;\r\n", "sep=;\r", "sep=;\n"} {
		f, err := Parse([]byte(directive), "data.csv")
		if err != nil || f.Len() != 0 || encodeSame(t, f, nil) != directive {
			t.Fatalf("%q: %+v (%v)", directive, f, err)
		}
		got := encodeSame(t, f, func(s *grid.Sheet) {
			s.Set(1, 1, grid.Cell{Kind: grid.Text, Text: "Key"})
			s.Set(1, 2, grid.Cell{Kind: grid.Text, Text: "Cost"})
		})
		want := directive + "Key;Cost" + directive[5:]
		if directive == "sep=;" {
			want = directive + "\nKey;Cost"
		}
		if got != want {
			t.Errorf("got %q want %q", got, want)
		}
	}
}

func TestSeparatorDoesNotEatData(t *testing.T) {
	for _, text := range []string{"sep=;;\n", "\nsep=;\n", "\"sep=;\"\n", " sep=;\n", "sep=\n", "sep=;\t\n"} {
		f, err := Parse([]byte(text), "data.csv")
		if err != nil || f.directive != "" || encodeSame(t, f, nil) != text {
			t.Errorf("treated %q as a directive: %+v (%v)", text, f, err)
		}
	}
	f, err := Parse([]byte("sep=;\r\nA;B\nC;\"oops"), "data.csv")
	if err != nil || f.Open != 3 {
		t.Fatalf("quote not on physical line 3: %+v (%v)", f, err)
	}
	for _, v := range []string{"sep=", "SeP=;", "sep=,"} {
		b, _, err := Encode(1, 1, func(r, c int) (grid.Cell, grid.Format, error) {
			return grid.Cell{Kind: grid.Text, Text: v}, grid.Format{}, nil
		}, DefaultDialect("x.csv"), nil, false)
		if err != nil {
			t.Fatal(err)
		}
		f, err := Parse(b, "x.csv")
		if err != nil || f.Len() != 1 || f.Row(0)[0] != v {
			t.Errorf("lost %q in %q (%v)", v, b, err)
		}
	}
}
