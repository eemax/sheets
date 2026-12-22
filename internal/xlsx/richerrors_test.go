package xlsx

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// savedByExcel is a workbook desktop Excel saved, with a text in the way of
// the dynamic array in D2: it stores #VALUE! there and #SPILL! beside it.
const savedByExcel = "../../scripts/oracle/testdata/saved-spill.xlsx"

func partOf(t *testing.T, data []byte, name string) string {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	for _, f := range zr.File {
		if strings.EqualFold(f.Name, name) {
			rc, err := f.Open()
			if err != nil {
				t.Fatal(err)
			}
			defer rc.Close()
			b, err := io.ReadAll(rc)
			if err != nil {
				t.Fatal(err)
			}
			return string(b)
		}
	}
	return ""
}

// The errors Excel saved read as what they are, not as the #VALUE! they are
// stored as; an error type sheets does not know stays the #VALUE! stored.
func TestReadsNewerErrors(t *testing.T) {
	data, err := os.ReadFile(savedByExcel)
	if err != nil {
		t.Fatal(err)
	}
	wb, err := ReadBytes(data)
	if err != nil {
		t.Fatal(err)
	}
	if c := wb.Sheets[0].Get(2, 4); c.Kind != grid.Error || c.Text != "#SPILL!" || c.Pending {
		t.Errorf("D2 is %+v", c)
	}
	const structure, value = "xl/richData/rdrichvaluestructure.xml", "xl/richData/rdrichvalue.xml"
	meta, values, shapes := partOf(t, data, "xl/metadata.xml"), partOf(t, data, value), partOf(t, data, structure)
	if got := richErrors([]byte(meta), []byte(values), []byte(shapes)); !reflect.DeepEqual(got, map[int]string{1: "#SPILL!"}) {
		t.Fatalf("the errors read: %v", got)
	}
	keys := regexp.MustCompile(`<k n="([^"]+)"`).FindAllStringSubmatch(shapes, -1)
	at := -1
	for i, k := range keys {
		if k[1] == "errorType" {
			at = i
		}
	}
	vs := regexp.MustCompile(`<v>[^<]*</v>`).FindAllStringIndex(values, -1)
	if at < 0 || at >= len(vs) {
		t.Fatalf("no errorType in %s", shapes)
	}
	with := func(typ string) string { return values[:vs[at][0]] + "<v>" + typ + "</v>" + values[vs[at][1]:] }
	for typ, want := range map[string]map[int]string{"13": {1: "#CALC!"}, "12": {1: "#FIELD!"}, "19": {1: "#TIMEOUT!"}, "14": {}, "18": {}, "99": {}} {
		if got := richErrors([]byte(meta), []byte(with(typ)), []byte(shapes)); !reflect.DeepEqual(got, want) {
			t.Errorf("error type %s reads as %v, want %v", typ, got, want)
		}
	}
}

// TestValueMetadata: what is written over an error Excel saved replaces it,
// formula and metadata, in both editors; an edit elsewhere leaves both to the
// byte. It fails too when excelize renames the fields dropValueMeta reaches:
// the old formula would stand under the new value again.
func TestValueMetadata(t *testing.T) {
	cellD2 := regexp.MustCompile(`<c r="D2".*?(?:/>|</c>)`)
	src, err := os.ReadFile(savedByExcel)
	if err != nil {
		t.Fatal(err)
	}
	for _, stream := range []string{"never", "always"} {
		t.Setenv("SHEETS_STREAM", stream)
		for name, c := range map[string]struct {
			edit func(e *Auto) error
			want string // of D2, as a pattern
		}{
			"a number over it":  {func(e *Auto) error { return e.Set("Data", 2, 4, input.Parse("5", false)) }, `^<c r="D2"><v>5</v></c>$`},
			"a formula over it": {func(e *Auto) error { return e.Set("Data", 2, 4, input.Parse("=B2+1", false)) }, `^<c r="D2"><f>B2\+1</f><v>4</v></c>$`},
			"nothing over it":   {func(e *Auto) error { return e.Set("Data", 2, 4, input.Value{}) }, `^$|^<c r="D2"/>$`},
			"an edit elsewhere": {func(e *Auto) error { return e.Set("Data", 9, 1, input.Parse("x", false)) }, `^<c r="D2" t="e" cm="1" vm="1"><f t="array".*B2:B4\*2</f><v>#VALUE!</v></c>$`},
		} {
			path := filepath.Join(t.TempDir(), "b.xlsx")
			if err := os.WriteFile(path, src, 0o644); err != nil {
				t.Fatal(err)
			}
			e, err := OpenAuto(path, src)
			if err != nil {
				t.Fatal(err)
			}
			if err := c.edit(e); err != nil {
				t.Fatalf("%s: %s: %v", stream, name, err)
			}
			if err := e.Save(false); err != nil {
				t.Fatalf("%s: %s: %v", stream, name, err)
			}
			e.Close()
			out, _ := os.ReadFile(path)
			got := cellD2.FindString(partOf(t, out, "xl/worksheets/sheet1.xml"))
			if !regexp.MustCompile(c.want).MatchString(got) {
				t.Errorf("%s: %s: D2 is %s", stream, name, got)
			}
			if name == "an edit elsewhere" {
				for _, part := range []string{"xl/metadata.xml", "xl/richData/rdrichvalue.xml", "xl/richData/rdrichvaluestructure.xml"} {
					if partOf(t, out, part) != partOf(t, src, part) {
						t.Errorf("%s: %s: %s changed", stream, name, part)
					}
				}
			}
		}
	}
}
