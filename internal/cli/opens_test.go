package cli

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// Every file sheets saves opens in Excel (docs/excel-findings.md, part 1).

// opensBook writes Data!A1:C4, with a formula, and a sheet Other.
func opensBook(t *testing.T) string {
	t.Helper()
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	path := filepath.Join(dir, "b.xlsx")
	if out, code := runCLI("Name\tQty\tTwice\nb\t2\t=B2*2\nc\t3\t=SUMIF(A2:A4,\"c\",B2:B4)\na\t4\t=B4*2\n", "write", path, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	if out, code := runCLI("", "sheet", "add", path, "Other"); code != 0 {
		t.Fatal(out)
	}
	return path
}

// opens fails when a file holds what Excel refuses, by sheets' own rules and
// by the oracle's, which were written apart.
func opens(t *testing.T, about, path string) {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	rs, err := xlsx.Refusals(data)
	if err != nil {
		t.Fatal(err)
	}
	if len(rs) > 0 {
		t.Errorf("%s: saved a file Excel refuses: %v", about, rs)
	}
	if why := excel.Broken(data); why != "" {
		t.Errorf("%s: saved a file Excel refuses: %s", about, why)
	}
}

// TestEverySaveOpens has each command that can bring content into a file
// bring each kind Excel refuses. It either stores it in a form Excel opens,
// or stops, says where and why, and leaves the file as it was.
func TestEverySaveOpens(t *testing.T) {
	long := strings.Repeat("x", 32768)
	type edit struct {
		stdin string
		args  []string
	}
	e := func(args ...string) edit { return edit{"", args} }
	in := func(stdin string, args ...string) edit { return edit{stdin, args} }
	// stored are contents a cell takes: each comes in by every way to write one.
	type content struct {
		name, text string
		stops      bool
	}
	contents := []content{
		{"a number no formula holds", "=1E308*10", true},
		{"an empty third argument", `=SUMIF(A2:A4,"b",)`, true},
		{"a calculation where cells go", `=COUNTIF(B2:B4*1,2)`, true},
		{"a wrong count of arguments", `=ROUND(B2)`, true},
		{"a newer error in a formula", `=IF(B2=#SPILL!,1,2)`, true},
		{"an array of uneven rows", `=SUM({1,2;3})`, true},
		{"a text too long", long, true},
		{"#SPILL!", "=B2:B4*2", false}, // blocked by the text below it
		{"#CALC!", "=FILTER(B2:B4,B2:B4>9)", false},
		{"#CALC! under a formula", "=ERROR.TYPE(FILTER(B2:B4,B2:B4>9))", false},
		{"#CALC! passed on", "=@FILTER(B2:B4,B2:B4>9)+1", false},
		{"#SPILL! as text", "#SPILL!", false},
	}
	js := func(s string) string { return "`" + s + "`" }
	for _, stream := range []string{"never", "always"} {
		for _, c := range contents {
			ways := map[string]edit{
				"set":    e("set", "@", "Data!E2", c.text),
				"write":  in(`"`+strings.ReplaceAll(c.text, `"`, `""`)+"\",1\n", "write", "@", "Data!E2"), // the 1 makes it CSV
				"do":     in("set Data!H1 1\nset Data!E2 '"+strings.ReplaceAll(c.text, "'", `'\''`)+"'\n", "do", "@"),
				"script": in("", "script", "@", "-e", "workbook.getWorksheet('Data').getRange('E2').setValue("+js(c.text)+")"),
			}
			for way, ed := range ways {
				t.Run(stream+"/"+c.name+"/"+way, func(t *testing.T) {
					t.Setenv("SHEETS_STREAM", stream)
					path := opensBook(t)
					if c.name == "#SPILL!" {
						runCLI("", "set", path, "Data!E3", "in the way")
					}
					before, _ := os.ReadFile(path)
					out, code := runCLI(ed.stdin, at(ed.args, path)...)
					after, _ := os.ReadFile(path)
					opens(t, way, path)
					if stopped := code != 0 && bytes.Equal(before, after); stopped != c.stops {
						t.Fatalf("exit %d, file changed %v:\n%.400s", code, !bytes.Equal(before, after), out)
					}
					if c.stops && !(strings.Contains(out, "E2") && strings.Contains(out, "Excel cannot load") || strings.Contains(out, "above the 32,767")) {
						t.Errorf("does not say where and why:\n%.400s", out)
					}
				})
			}
		}
		// The commands that make a formula, a rule or a place of their own.
		for name, ed := range map[string]edit{
			"replace in formulas":  e("replace", "@", ",B2:B4)", ",)", "Data", "--formulas"),
			"replace values":       e("replace", "@", "b", "=1E308*1", "Data!A2"),
			"cond formula":         e("cond", "@", "Data!A2:A4", "=SUMIF(A2:A4,1,)>0", "bold"),
			"cond compare":         e("cond", "@", "Data!A2:A4", "> =1E308*10", "bold"),
			"validate formula":     e("validate", "@", "Data!A2:A4", "formula", "=1E308*10>A2"),
			"validate list":        e("validate", "@", "Data!A2:A4", "list", "=OFFSET(1,1,1)"),
			"validate whole":       e("validate", "@", "Data!A2:A4", "whole", ">= =1E308*10"),
			"link text":            e("link", "@", "Data!E2", "https://example.com", "--text", long),
			"script formula":       e("script", "@", "-e", "workbook.getWorksheet('Data').getRange('E2').setFormula('=ROUND(1)')"),
			"script merge":         e("script", "@", "-e", "let s=workbook.getWorksheet('Data');s.getRange('E1:F2').merge();s.getRange('F2:G3').merge()"),
			"script name":          e("script", "@", "-e", "workbook.addNamedItem('Bad','=1E308*10')"),
			"filter":               e("filter", "@", "Data!A1:C4", "B > 1"),
			"filter long":          e("filter", "@", "Data!A1:C4", "A = "+long[:300]),
			"fill":                 e("fill", "@", "Data!A2:C2", "--count", "6"),
			"sort":                 e("sort", "@", "Data!A1:C4", "Name"),
			"fmt":                  e("fmt", "@"),
			"copy":                 e("copy", "@", "Data!A1:C4", "Other!B2"),
			"move":                 e("move", "@", "Data!A1:C4", "Other!B2"),
			"rows delete":          e("rows", "delete", "@", "Data!2"),
			"cols delete":          e("cols", "delete", "@", "Data!B"),
			"sheet copy":           e("sheet", "copy", "@", "Data", "Copy"),
			"sheet delete":         e("sheet", "delete", "@", "Other"),
			"append at an odd row": in("z\t9\n", "write", "@", "Data!A1", "--append"),
		} {
			t.Run(stream+"/"+name, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", stream)
				path := opensBook(t)
				before, _ := os.ReadFile(path)
				out, code := runCLI(ed.stdin, at(ed.args, path)...)
				after, _ := os.ReadFile(path)
				opens(t, name, path)
				if code != 0 && !bytes.Equal(before, after) {
					t.Errorf("exit %d, and the file changed:\n%s", code, out)
				}
				t.Logf("exit %d: %.200s", code, out)
			})
		}
		// Errors stored by commands that move or copy cells which hold them.
		for name, args := range map[string][]string{
			"copy": {"copy", "@", "Data!E2", "Other!B2"}, "copy values": {"copy", "@", "Data!E2", "Other!B2", "--values"},
			"move": {"move", "@", "Data!E2", "Other!B2"}, "sheet copy": {"sheet", "copy", "@", "Data", "Copy"},
			"rows insert": {"rows", "insert", "@", "Data!1"}, "cols delete": {"cols", "delete", "@", "Data!A"},
			"sort": {"sort", "@", "Data!A1:E4", "Name"}, "fmt": {"fmt", "@"}, "note": {"note", "@", "Data!E2", "hm"},
		} {
			t.Run(stream+"/#CALC! through "+name, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", stream)
				path := opensBook(t)
				if out, code := runCLI("", "set", path, "Data!E1", "Big", "Data!E2", "=@FILTER(B2:B4,B2:B4>9)"); code != 0 {
					t.Fatal(out)
				}
				before, _ := os.ReadFile(path)
				out, code := runCLI("", at(args, path)...)
				if after, _ := os.ReadFile(path); code != 0 && !bytes.Equal(before, after) {
					t.Fatalf("exit %d, and the file changed:\n%s", code, out)
				}
				opens(t, name, path)
			})
		}
	}
}

// at puts a path where @ stands.
func at(args []string, path string) []string {
	out := append([]string{}, args...)
	for i, a := range out {
		if a == "@" {
			out[i] = path
		}
	}
	return out
}

// plant rewrites a part of a workbook as another program might have.
func plant(t *testing.T, path, part, old, with string) {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	var buf bytes.Buffer
	zw, found := zip.NewWriter(&buf), false
	for _, f := range zr.File {
		rc, _ := f.Open()
		b, _ := io.ReadAll(rc)
		rc.Close()
		if f.Name == part {
			if loc := regexp.MustCompile(old).FindSubmatchIndex(b); loc != nil {
				found = true
				b = append(regexp.MustCompile(old).Expand(append([]byte{}, b[:loc[0]]...), []byte(with), b, loc), b[loc[1]:]...)
			}
		}
		w, _ := zw.Create(f.Name)
		w.Write(b)
	}
	if !found {
		t.Fatalf("%s has no %s", part, old)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
}

// refusedKinds puts each kind of content Excel refuses into opensBook's file.
var refusedKinds = map[string][3]string{
	"formula":    {"xl/worksheets/sheet1.xml", `(<f>)B2\*2`, "${1}1E308*10"},
	"error":      {"xl/worksheets/sheet1.xml", `<c r="C2"[^>]*><f>B2\*2</f><v>4</v>`, `<c r="C2" t="e"><f>B2*2</f><v>#NOPE!</v>`},
	"boolean":    {"xl/worksheets/sheet1.xml", `<c r="B2"([^>]*)><v>2</v>`, `<c r="B2" t="b"><v>2</v>`},
	"number":     {"xl/worksheets/sheet1.xml", `<c r="B2"([^>]*)><v>2</v>`, `<c r="B2"><v>NaN</v>`},
	"text":       {"xl/worksheets/sheet1.xml", `<c r="B2"([^>]*)><v>2</v>`, `<c r="B2" t="inlineStr"><is><t>` + strings.Repeat("x", 32768) + `</t></is>`},
	"style":      {"xl/worksheets/sheet1.xml", `<c r="B2"`, `<c r="B2" s="999"`},
	"metadata":   {"xl/worksheets/sheet1.xml", `<c r="B2"`, `<c r="B2" vm="7"`},
	"cell twice": {"xl/worksheets/sheet1.xml", `(<c r="B2"[^>]*><v>2</v></c>)`, "$1$1"},
	"rows":       {"xl/worksheets/sheet1.xml", `(<row r="2".*?</row>)(<row r="3".*?</row>)`, "$2$1"},
	"merges":     {"xl/worksheets/sheet1.xml", `</sheetData>`, `</sheetData><mergeCells count="2"><mergeCell ref="E1:F2"/><mergeCell ref="F2:G3"/></mergeCells>`},
	"name":       {"xl/workbook.xml", `</sheets>`, `</sheets><definedNames><definedName name="Bad">1E308*10</definedName></definedNames>`},
}

// TestGuard: whatever way a refused file is made, saving it stops, unless
// the error in it has a form Excel opens; the file on disk stays.
func TestGuard(t *testing.T) {
	for kind, how := range refusedKinds {
		t.Run(kind, func(t *testing.T) {
			path := opensBook(t)
			was, _ := os.ReadFile(path)
			bad := path + ".bad"
			os.WriteFile(bad, was, 0o644)
			plant(t, bad, how[0], how[1], how[2])
			data, _ := os.ReadFile(bad)
			if rs, err := xlsx.Refusals(data); err != nil || len(rs) == 0 {
				t.Fatalf("not found refused: %v %v", rs, err)
			}
			err := xlsx.SaveData(path, data)
			now, _ := os.ReadFile(path)
			if kind == "error" {
				if err != nil {
					t.Fatal(err)
				}
				opens(t, kind, path)
				return
			}
			if err == nil || !strings.Contains(err.Error(), "the file is as it was. What to do: ") {
				t.Errorf("the save says: %v", err)
			}
			if !bytes.Equal(was, now) {
				t.Error("the file changed")
			}
		})
	}
}

// A file that did not open before stays editable: the save goes through,
// and a warning names what Excel still refuses. Once nothing it is known to
// refuse is left, the warning says so, and check finds nothing either.
func TestEditUnopenable(t *testing.T) {
	for _, stream := range []string{"never", "always"} {
		t.Setenv("SHEETS_STREAM", stream)
		path := opensBook(t)
		how := refusedKinds["formula"]
		plant(t, path, how[0], how[1], how[2])
		check, _ := runCLI("", "check", path, "--json")
		if !strings.Contains(check, `"rule":"will-not-open","severity":"error","sheet":"Data","cells":["C2"]`) {
			t.Errorf("%s: check does not name it:\n%s", stream, check)
		}
		out, code := runCLI("", "set", path, "Data!H9", "1")
		if code != 0 || !strings.Contains(out, "warning: Excel would not open this file before this change, and still will not: Data!C2: Excel cannot load =1E308*10") {
			t.Errorf("%s: an edit elsewhere: exit %d:\n%s", stream, code, out)
		}
		// One more of the kind is this edit's.
		if out, code := runCLI("", "copy", path, "Data!C2", "Data!H2"); code == 0 || !strings.Contains(out, "Nothing was saved") {
			t.Errorf("%s: a copy of it: exit %d:\n%s", stream, code, out)
		}
		out, code = runCLI("", "set", path, "Data!C2", "=B2*2")
		if code != 0 || !strings.Contains(out, "Nothing it is known to refuse is left in it") {
			t.Errorf("%s: the repair: exit %d:\n%s", stream, code, out)
		}
		opens(t, stream, path)
		if out, _ := runCLI("", "check", path); strings.Contains(out, "will not open") {
			t.Errorf("%s: check still finds:\n%s", stream, out)
		}
	}
}

// What an edit does to a #SPILL! Excel itself saved, in both editors, where
// desktop Excel's own answer is not recorded (excel-edits has set, clear,
// copy and a row deleted; Excel cuts through the clipboard alone). The old
// formula used to stand under what was written over it.
func TestOverExcelsSpill(t *testing.T) {
	src, err := os.ReadFile("../../scripts/oracle/testdata/saved-spill.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	for _, stream := range []string{"never", "always"} {
		for name, c := range map[string]struct {
			args []string
			want string // Data!D1:F4, as read prints it
			code int
		}{
			"a cell moved over it":       {[]string{"move", "@", "B1", "D2"}, "2|Units||;3|x||", 0},
			"moved to where it has room": {[]string{"move", "@", "D2", "F2"}, "2|||6;3|x||2;4|||4", 0},
			"its formula replaced":       {[]string{"replace", "@", "B2:B4", "B3:B4", "--formulas"}, "2|#SPILL!||;3|x||", 0},
			"its error replaced":         {[]string{"replace", "@", "#SPILL!", "5"}, "2|#SPILL!||;3|x||", 0},
			"its row sorted":             {[]string{"sort", "@", "A1:D4", "Item"}, "2|#SPILL!||;3|x||", 1},
			"its value copied":           {[]string{"copy", "@", "D2", "F2", "--values"}, "2|#SPILL!||#SPILL!;3|x||", 0},
			"its row deleted":            {[]string{"rows", "delete", "@", "2"}, "2|x||", 0},
			"written over by write":      {[]string{"write", "@", "D2"}, "2|7||;3|x||", 0},
		} {
			t.Run(stream+"/"+name, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", stream)
				dir := t.TempDir()
				t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
				path := filepath.Join(dir, "b.xlsx")
				if err := os.WriteFile(path, src, 0o644); err != nil {
					t.Fatal(err)
				}
				if out, code := runCLI("7\n", at(c.args, path)...); code != c.code {
					t.Fatalf("exit %d: %s", code, out)
				}
				opens(t, name, path)
				out, _ := runCLI("", "read", path, "D1:F4")
				var got []string
				for _, l := range strings.Split(out, "\n") {
					if f := strings.Split(l, "\t"); len(f) > 1 && f[0] != "" {
						for len(f) < 4 {
							f = append(f, "")
						}
						if strings.Join(f[1:], "") != "" {
							got = append(got, strings.Join(f, "|"))
						}
					}
				}
				if s := strings.Join(got, ";"); s != c.want {
					t.Errorf("holds %s, want %s", s, c.want)
				}
			})
		}
	}
}

// spelled is a workbook written by hand, in a way Excel does not write one:
// B2 stores a #SPILL!, B1 the formula given, and the name Total what follows.
func spelled(t *testing.T, how, b1, name string) string {
	t.Helper()
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	sheet := `<worksheet xmlns="` + main + `"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>` + b1 + `</f><v>1</v></c></row>` +
		`<row r="2"><c r="A2"><v>2</v></c><c r="B2" t="e"><f>A1:A2*2</f><v>#SPILL!</v></c></row></sheetData></worksheet>`
	book := `<workbook xmlns="` + main + `" xmlns:r="` + rels + `"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Total">` + name + `</definedName></definedNames></workbook>`
	switch how {
	case "no addresses":
		sheet = regexp.MustCompile(` r="[A-Z]*\d+"`).ReplaceAllString(sheet, "")
	case "a space kept":
		sheet = strings.ReplaceAll(sheet, "<v>", `<v xml:space="preserve">`)
	case "a prefix":
		prefix := func(s string) string {
			return strings.Replace(regexp.MustCompile(`<(/?)(\w)`).ReplaceAllString(s, "<${1}x:$2"), "xmlns=", "xmlns:x=", 1)
		}
		sheet, book = prefix(sheet), prefix(book)
	}
	const pkg = "http://schemas.openxmlformats.org/package/2006/"
	const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, p := range [][2]string{
		{"[Content_Types].xml", `<Types xmlns="` + pkg + `content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="` + ct + `sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="` + ct + `worksheet+xml"/></Types>`},
		{"_rels/.rels", `<Relationships xmlns="` + pkg + `relationships"><Relationship Id="rId1" Type="` + rels + `/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", book},
		{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="` + pkg + `relationships"><Relationship Id="rId1" Type="` + rels + `/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`},
		{"xl/worksheets/sheet1.xml", sheet},
	} {
		w, _ := zw.Create(p[0])
		io.WriteString(w, p[1])
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, "b.xlsx")
	if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
	return path
}

// A file is looked through, mended and edited however another program spells
// it: cells that do not say where they are, a prefix on every element.
func TestOtherSpellings(t *testing.T) {
	for _, how := range []string{"as Excel does", "no addresses", "a space kept", "a prefix"} {
		for _, stream := range []string{"never", "always"} {
			t.Run(how+"/"+stream, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", stream)
				bad := spelled(t, how, "ROUND(A1)", "1E308*10")
				check, _ := runCLI("", "check", bad)
				for _, want := range []string{"Excel cannot load =ROUND(A1)", "#SPILL! is stored as it is", "name Total: Excel cannot load =1E308*10"} {
					if !strings.Contains(check, want) {
						t.Errorf("check does not say %q:\n%s", want, check)
					}
				}
				// The faults were there: an edit elsewhere is not to blame.
				if out, code := runCLI("", "set", bad, "S!E5", "1"); code != 0 || !strings.Contains(out, "and still will not: S!B1: Excel cannot load =ROUND(A1)") {
					t.Errorf("an edit elsewhere: exit %d:\n%s", code, out)
				}

				path := spelled(t, how, "ROUND(A1,0)", "S!$A$1")
				if out, code := runCLI("", "check", "--fix", path); strings.Contains(out, "will not open") {
					t.Errorf("check --fix: exit %d:\n%s", code, out)
				}
				opens(t, "check --fix", path)

				path = spelled(t, how, "ROUND(A1,0)", "S!$A$1")
				if out, code := runCLI("", "set", path, "S!E5", "1"); code != 0 || !strings.Contains(out, "Nothing it is known to refuse is left in it") {
					t.Errorf("an edit: exit %d:\n%s", code, out)
				}
				opens(t, "an edit", path)
			})
		}
	}
}

// Where an error stored as it is cannot be given Excel's form, nothing says
// that it was: the names without a prefix are another vocabulary's here.
func TestLeftAsItIs(t *testing.T) {
	path := spelled(t, "a prefix", "ROUND(A1,0)", "S!$A$1")
	plant(t, path, "xl/worksheets/sheet1.xml", "xmlns:x=", `xmlns="urn:other" xmlns:x=`)
	for range 2 {
		if out, _ := runCLI("", "check", "--fix", path); strings.Contains(out, "restored") || !strings.Contains(out, "will not open this file: #SPILL!") || strings.Contains(out, "What to do: sheets check --fix") {
			t.Errorf("check --fix:\n%s", out)
		}
	}
}

// TestCalcChain: Excel lists the cells that hold formulas in every workbook it
// saves (calcChain), and refuses the file when one of them holds none. An edit
// that takes a formula away, or moves one, leaves the list out, in both
// editors; the list another program broke is named by check, and left out by
// its fix; and undo gives the file back with its list.
func TestCalcChain(t *testing.T) {
	const part = "xl/calcChain.xml"
	book := func(t *testing.T, cells string) string {
		t.Helper()
		r := excel.Refusal{Chain: cells}
		dir := t.TempDir()
		t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
		path := filepath.Join(dir, "book.xlsx")
		if err := os.WriteFile(path, r.Book(), 0o644); err != nil {
			t.Fatal(err)
		}
		return path
	}
	has := func(t *testing.T, path string) bool {
		t.Helper()
		data, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		return bytes.Contains(data, []byte(part))
	}
	for _, stream := range []string{"never", "always"} {
		t.Run(stream, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", stream)
			for _, args := range [][]string{
				{"set", "BOOK", "S!B1", "5"}, {"set", "BOOK", "S!D9", "5"}, {"clear", "BOOK", "S!B1"},
				{"rows", "insert", "BOOK", "S!1"}, {"rows", "delete", "BOOK", "S!1"}, {"cols", "insert", "BOOK", "S!A"},
				{"move", "BOOK", "S!B1", "S!D4"}, {"write", "BOOK", "S!B1", "--from", "tsv"}, {"style", "BOOK", "S!B1", "bold"},
			} {
				path := book(t, "B1")
				before, _ := os.ReadFile(path)
				cmd := slices.Clone(args)
				cmd[slices.Index(cmd, "BOOK")] = path
				if out, code := runCLI("7\n", cmd...); code != 0 {
					t.Errorf("%v: exit %d:\n%s", args, code, out)
				}
				opens(t, strings.Join(args, " "), path)
				if has(t, path) {
					t.Errorf("%v kept the list", args)
				}
				if out, code := runCLI("", "undo", path); code != 0 {
					t.Errorf("undo of %v: exit %d:\n%s", args, code, out)
				}
				if after, _ := os.ReadFile(path); !bytes.Equal(before, after) {
					t.Errorf("undo of %v does not give the file back", args)
				}
			}
			for _, cells := range []string{"B1 A1", "B1 Z9", "nothing"} {
				path := book(t, cells)
				if out, _ := runCLI("", "check", path); !strings.Contains(out, "will not open this file") || !strings.Contains(out, "calcChain") {
					t.Errorf("check of a list of %s:\n%s", cells, out)
				}
				if out, _ := runCLI("", "check", "--fix", path); !strings.Contains(out, "left out the file's list of formula cells") {
					t.Errorf("check --fix of a list of %s:\n%s", cells, out)
				}
				opens(t, "check --fix", path)
				path = book(t, cells)
				if out, code := runCLI("", "set", path, "S!D9", "5"); code != 0 || !strings.Contains(out, "Excel would not open this file before this change") {
					t.Errorf("an edit of a list of %s: exit %d:\n%s", cells, code, out)
				}
				opens(t, "an edit", path)
			}
			if out, _ := runCLI("", "check", book(t, "B1 B1")); strings.Contains(out, "will not open") {
				t.Errorf("a list Excel takes:\n%s", out)
			}
		})
	}
}

// TestCalcChainExcelsBooks: the edits that add, move or take away formula cells
// as Excel does (new rows and columns with their formulas, tables that grow,
// table columns, names), on workbooks Excel saved, which list their formula
// cells: the list goes, Excel opens what is saved, and undo gives it back.
func TestCalcChainExcelsBooks(t *testing.T) {
	const part = "xl/calcChain.xml"
	js := func(s string) []string { return []string{"script", "@", "-e", s} }
	do := func(lines ...string) []string { return append([]string{"do", "@"}, lines...) }
	for _, c := range []struct {
		book string
		args []string
	}{
		{"calc", []string{"rows", "insert", "@", "FMid!3", "-n", "2"}}, // in a table, whose formulas fill in
		{"calc", []string{"rows", "insert", "@", "FMid!2"}},            // its first row
		{"calc", []string{"rows", "delete", "@", "FMid!3"}},
		{"calc", []string{"cols", "insert", "@", "FMid!B"}},
		{"calc", []string{"cols", "delete", "@", "FMid!E"}}, // the calculated column
		{"calc", []string{"set", "@", "FMid!A7", "new"}},    // the table grows by a row
		{"calc", []string{"write", "@", "FMid", "--append"}},
		{"calc", []string{"cols", "insert", "@", "tFMid_x[Net]", "=[@Price]*2"}},
		{"calc", []string{"cols", "delete", "@", "tFMid_x[Calc]"}},
		{"calc", []string{"name", "@", "nFMid", "--rename", "Prices"}},
		{"calc", []string{"name", "@", "nFMid", "--delete", "--force"}},
		{"calc", []string{"name", "@", "FMid!B2", "Rate"}},
		{"rows", []string{"sheet", "copy", "@", "AboveTotal", "Two"}},
		{"calc", do("rows insert FMid!3", "set FMid!A8 new", "cols insert 'tFMid_x[Net]' '=[@Price]*2'", "cols delete 'tFMid_x[Calc]'", "name FMid!B2 Rate")},
		{"calc", js("let s=workbook.getWorksheet('FMid');s.getRange('3:3').insert(ExcelScript.InsertShiftDirection.down);s.getRange('A8').setValue('new')")},
		{"tablecols", []string{"cols", "insert", "@", "tKMid_x[New]", "=[@Price]+1", "--before", "Net"}},
		{"tablecols", []string{"cols", "delete", "@", "tKTotal_x[Net]"}}, // with its total
		{"tablecols", []string{"set", "@", "KMid!G1", "More"}},           // a header beside it
		{"rows", []string{"rows", "insert", "@", "AboveTotal!4"}},        // a plain range
		{"rows", []string{"write", "@", "Mid", "--append"}},
		{"cols", []string{"cols", "insert", "@", "CEnd!E"}},
		// Formulas that spill, stretch or read whole columns, taken in and
		// taken away; rows a filter hides; and a sheet moved.
		{"calc", []string{"set", "@", "FMid!L20", "=B2:B4*2", "FMid!P20", "=SUM(L20#)", "FMid!Q20", "=SUMIF(A:A,\"i2\",B1)"}},
		{"calc", do("set FMid!L20 =B2:B4*2", "set FMid!P20 '=SUM(L20:L22)'", "clear FMid!L20:L22")},
		{"calc", do("set FMid!L20 =@B:B", "set FMid!L20 5", "rows delete FMid!2")},
		{"filtered", []string{"rows", "delete", "@", "Filtered!1"}},
		{"filtered", []string{"rows", "delete", "@", "Filtered!2:4"}},
		{"filtered", []string{"view", "@", "Filtered", "--show", "3"}},
		{"filtered", []string{"set", "@", "Table!B9", "1280"}},
		{"filtered", []string{"clear", "@", "Sums!A1:C3"}},
		{"filtered", []string{"sheet", "move", "@", "Sums", "--first"}},
		{"filtered", []string{"sheet", "delete", "@", "Table", "--force"}},
	} {
		for _, stream := range []string{"never", "always"} {
			t.Run(stream+"/"+c.book+" "+strings.Join(c.args, " "), func(t *testing.T) {
				dir := t.TempDir()
				t.Setenv("SHEETS_STREAM", stream)
				t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
				from := "../xlsx/testdata/edits/" + c.book + "-excel.xlsx"
				if c.book == "filtered" {
					from = "testdata/excel-edits/books/filtered.xlsx"
				}
				before, err := os.ReadFile(from)
				if err != nil {
					t.Fatal(err)
				}
				if !bytes.Contains(before, []byte(part)) {
					t.Fatal("the workbook lists no formula cells")
				}
				path := filepath.Join(dir, "book.xlsx")
				if err := os.WriteFile(path, before, 0o644); err != nil {
					t.Fatal(err)
				}
				out, code := runCLI("new\t7\n", at(c.args, path)...)
				if code != 0 {
					t.Fatalf("exit %d:\n%s", code, out)
				}
				after, _ := os.ReadFile(path)
				if bytes.Equal(before, after) {
					t.Fatalf("nothing changed:\n%s", out)
				}
				opens(t, "the edit", path)
				if bytes.Contains(after, []byte(part)) {
					t.Error("the edit kept the list")
				}
				if out, _ := runCLI("", "check", path); !strings.Contains(out, " 0 stale") || !strings.Contains(out, " 0 differ") {
					t.Errorf("check:\n%s", out)
				}
				if out, code := runCLI("", "undo", path); code != 0 {
					t.Errorf("undo: exit %d:\n%s", code, out)
				}
				if back, _ := os.ReadFile(path); !bytes.Equal(before, back) {
					t.Error("undo does not give the file back")
				}
			})
		}
	}
}
