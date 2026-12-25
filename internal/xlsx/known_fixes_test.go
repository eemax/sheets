package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Six bugs the fuzzer found and listed in its known.txt, fixed 2026-12-22:
// each here with every shape of it known, in both editors.

type bothEditor interface {
	editor
	Workbook() *grid.Workbook
	CopySheet(from, to string) ([]string, error)
	InsertCols(sheet string, at, n int) error
	DeleteCols(sheet string, from, to int) error
	SortRange(sheet string, r grid.Range, keys []SortKey) (SortResult, error)
	CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (RangeResult, error)
	MoveRange(from string, src grid.Range, to string, at grid.Range) (RangeResult, error)
	ClearRange(sheet string, r grid.Range, w ClearWhat) (RangeResult, error)
	SetNote(sheet string, row, col int, text, author string) error
}

// inEditors runs fn once with each editor: open opens a file in it.
func inEditors(t *testing.T, fn func(t *testing.T, open func(path string) bothEditor)) {
	t.Run("full", func(t *testing.T) {
		fn(t, func(path string) bothEditor {
			e, err := OpenEditor(path, false)
			must(t, err)
			return e
		})
	})
	t.Run("stream", func(t *testing.T) {
		fn(t, func(path string) bothEditor {
			data, err := os.ReadFile(path)
			must(t, err)
			e, err := OpenAuto(path, data)
			must(t, err)
			return e
		})
	})
}

func copyOfFile(t *testing.T, name string) string {
	t.Helper()
	b, err := os.ReadFile(name)
	must(t, err)
	path := filepath.Join(t.TempDir(), "b.xlsx")
	must(t, os.WriteFile(path, b, 0o644))
	return path
}

// rewriteParts passes each part of a file through fn; a nil part is dropped.
func rewriteParts(t *testing.T, path string, fn func(name string, b []byte) []byte) {
	t.Helper()
	data, err := os.ReadFile(path)
	must(t, err)
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	must(t, err)
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		r, err := zf.Open()
		must(t, err)
		b, err := io.ReadAll(r)
		must(t, err)
		if b = fn(zf.Name, b); b == nil {
			continue
		}
		w, err := zw.Create(zf.Name)
		must(t, err)
		_, err = w.Write(b)
		must(t, err)
	}
	must(t, zw.Close())
	must(t, os.WriteFile(path, out.Bytes(), 0o644))
}

// drawingsBound checks that every prefix in the drawings of notes is
// declared, and gives the cells of their note shapes.
func drawingsBound(t *testing.T, file string) (cells []string) {
	t.Helper()
	data, err := os.ReadFile(file)
	must(t, err)
	ps, err := parts(data)
	must(t, err)
	row, col := regexp.MustCompile(`<x:Row>(\d+)</x:Row>`), regexp.MustCompile(`<x:Column>(\d+)</x:Column>`)
	for name, b := range ps {
		if !strings.HasSuffix(name, ".vml") {
			continue
		}
		dec := xml.NewDecoder(bytes.NewReader(b))
		shapes := 0
		for {
			tok, err := dec.Token() // resolves prefixes; one not declared stays as it is
			if errors.Is(err, io.EOF) {
				break
			}
			if err != nil {
				t.Fatalf("%s: %v\n%s", name, err, b)
			}
			if se, ok := tok.(xml.StartElement); ok {
				if se.Name.Space == "urn:schemas-microsoft-com:vml" && se.Name.Local == "shape" {
					shapes++
				}
				spaces := []string{se.Name.Space}
				for _, a := range se.Attr {
					if a.Name.Space != "xmlns" {
						spaces = append(spaces, a.Name.Space)
					}
				}
				for _, s := range spaces {
					if s != "" && !strings.Contains(s, ":") {
						t.Errorf("%s: <%s>: the prefix %q is not declared", name, se.Name.Local, s)
					}
				}
			}
		}
		if n := len(noteShape.FindAll(b, -1)); n != shapes {
			t.Errorf("%s: %d shapes, %d of them as Excel names them: %s", name, shapes, n, b)
		}
		for _, sh := range noteShape.FindAll(b, -1) {
			r, c := row.FindSubmatch(sh), col.FindSubmatch(sh)
			if r == nil || c == nil {
				t.Errorf("%s: a note shape without its cell: %s", name, sh)
				continue
			}
			cells = append(cells, path.Base(name)+" r"+string(r[1])+"c"+string(c[1]))
		}
	}
	slices.Sort(cells)
	return cells
}

const vmlNote = `<V:shape id="_x0000_s1026" type="#_x0000_t202" fillcolor="#ffffe1" O:insetmode="auto"DECL>` +
	`<V:fill color2="#ffffe1"/><V:textbox><div style="text-align:left">a > b<br></br></div></V:textbox>` +
	`<X:ClientData ObjectType="Note"><X:Anchor>1, 15, 0, 10, 3, 15, 4, 4</X:Anchor><X:AutoFill>False</X:AutoFill><X:Row>1</X:Row><X:Column>1</X:Column></X:ClientData></V:shape>`

// vmlWith is a drawing of one note (B2) with the prefixes and declarations
// given; an empty prefix is the default namespace.
func vmlWith(v, o, x, root, shape string) string {
	r := strings.NewReplacer("V:", v, "O:", o, "X:", x, "DECL", shape)
	return "<xml" + root + ">" + r.Replace(vmlNote) + "</xml>"
}

func TestNoteDrawingAnyPrefix(t *testing.T) {
	const nv, no, nx = "urn:schemas-microsoft-com:vml", "urn:schemas-microsoft-com:office:office", "urn:schemas-microsoft-com:office:excel"
	drawings := map[string]string{
		"openpyxl's": "",
		"Excel's":    vmlWith("v:", "o:", "x:", ` xmlns:v="`+nv+`" xmlns:o="`+no+`" xmlns:x="`+nx+`"`, ""),
		"swapped":    vmlWith("x:", "v:", "o:", ` xmlns:x="`+nv+`" xmlns:v="`+no+`" xmlns:o="`+nx+`"`, ""),
		"v taken":    vmlWith("w:", "o:", "x:", ` xmlns:w="`+nv+`" xmlns:o="`+no+`" xmlns:x="`+nx+`" xmlns:v="urn:other" v:mine="1"`, ""),
		"per shape":  vmlWith("a:", "b:", "c:", "", ` xmlns:a='`+nv+`' xmlns:b='`+no+`' xmlns:c='`+nx+`'`),
		"default":    vmlWith("", "o-1:", "x.y:", ` xmlns:o-1="`+no+`" xmlns:x.y="`+nx+`"`, ` xmlns="`+nv+`"`),
	}
	edits := []struct {
		name string
		fn   func(e bothEditor) error
		note string // where B2's note goes; "" when it goes
	}{
		{"rows inserted", func(e bothEditor) error { return e.InsertRows("Data", 1, 2) }, "r3c1"},
		{"row deleted", func(e bothEditor) error { return e.DeleteRows("Data", 1, 1) }, "r0c1"},
		{"its row deleted", func(e bothEditor) error { return e.DeleteRows("Data", 2, 2) }, ""},
		{"columns inserted", func(e bothEditor) error { return e.InsertCols("Data", 1, 1) }, "r1c2"},
		{"column deleted", func(e bothEditor) error { return e.DeleteCols("Data", 1, 1) }, "r1c0"},
	}
	for name, vml := range drawings {
		for _, ed := range edits {
			t.Run(name+"/"+ed.name, func(t *testing.T) {
				inEditors(t, func(t *testing.T, open func(string) bothEditor) {
					path := copyOfFile(t, "testdata/rich.xlsx")
					rewriteParts(t, path, func(name string, b []byte) []byte {
						if strings.HasSuffix(name, ".vml") && vml != "" {
							return []byte(vml)
						}
						return b
					})
					e := open(path)
					must(t, ed.fn(e))
					must(t, e.Save(false))
					var got []string
					for _, c := range drawingsBound(t, path) {
						got = append(got, c[strings.Index(c, " ")+1:])
					}
					if s := strings.Join(got, " "); s != ed.note {
						t.Errorf("note shapes at %q, want %q", s, ed.note)
					}
				})
			})
		}
	}
}

// TestShapeAddedDeclares: a note without a shape gets one, in a drawing
// that declares nothing of what the shape uses.
func TestShapeAddedDeclares(t *testing.T) {
	out := string(fitNoteShapes(canonicalVML([]byte(`<xml xmlns:q="urn:schemas-microsoft-com:vml"></xml>`)),
		[]byte(`<comments><commentList><comment ref="C4" authorId="0"/></commentList></comments>`)))
	for _, p := range []string{"v", "o", "x"} {
		if strings.Count(out, "xmlns:"+p+"=") != 1 {
			t.Errorf("%s is declared %d times in %s", p, strings.Count(out, "xmlns:"+p+"="), out)
		}
	}
}

func notesOn(t *testing.T, path string) string {
	t.Helper()
	wb, err := Read(path)
	must(t, err)
	var out []string
	for _, s := range wb.Sheets {
		for _, n := range s.Notes {
			first, _, _ := strings.Cut(n.Text, "\n")
			out = append(out, fmt.Sprintf("%s!%s %s", s.Name, grid.CellName(n.Row, n.Col), first))
		}
	}
	slices.Sort(out)
	return strings.Join(out, "; ")
}

// sharedAgain makes the copy's notes parts the original's, as sheets saved
// them before the copy got parts of its own.
func sharedAgain(t *testing.T, path string) {
	t.Helper()
	rewriteParts(t, path, func(name string, b []byte) []byte {
		switch name {
		case "xl/worksheets/_rels/sheet2.xml.rels":
			b = bytes.ReplaceAll(b, []byte("comments2.xml"), []byte("comments1.xml"))
			b = bytes.ReplaceAll(b, []byte("vmlDrawing2.vml"), []byte("vmlDrawing1.vml"))
			b = regexp.MustCompile(`threadedComment[2-9]\.xml`).ReplaceAll(b, []byte("threadedComment1.xml"))
		case "xl/comments2.xml", "xl/drawings/vmlDrawing2.vml", "xl/threadedComments/threadedComment2.xml":
			return nil
		case "[Content_Types].xml":
			b = regexp.MustCompile(`<Override [^>]*(comments|threadedComment)2\.xml"[^>]*>(</Override>)?`).ReplaceAll(b, nil)
		}
		return b
	})
}

func TestCopiedSheetKeepsItsNotes(t *testing.T) {
	was := "Data!A1 Names as entered; Data!B3 Is 47 right?"
	set := func(sheet string) func(e bothEditor) error {
		return func(e bothEditor) error { return e.Set(sheet, 9, 9, input.Value{Kind: grid.Text, Text: "x"}) }
	}
	edits := []struct {
		name string
		fn   func(e bothEditor) error
		want string
	}{
		{"a cell of the copy", set("Copy"), was + "; Copy!A1 Names as entered; Copy!B3 Is 47 right?"},
		{"a cell of the original", set("Data"), was + "; Copy!A1 Names as entered; Copy!B3 Is 47 right?"},
		{"rows into the copy", func(e bothEditor) error { return e.InsertRows("Copy", 1, 2) }, was + "; Copy!A3 Names as entered; Copy!B5 Is 47 right?"},
		{"rows into the original", func(e bothEditor) error { return e.InsertRows("Data", 2, 1) }, "Data!A1 Names as entered; Data!B4 Is 47 right?; Copy!A1 Names as entered; Copy!B3 Is 47 right?"},
		{"a column into the copy", func(e bothEditor) error { return e.InsertCols("Copy", 1, 1) }, was + "; Copy!B1 Names as entered; Copy!C3 Is 47 right?"},
		{"the original's note replaced", func(e bothEditor) error { return e.SetNote("Data", 1, 1, "new", "a") }, "Data!A1 new; Data!B3 Is 47 right?; Copy!A1 Names as entered; Copy!B3 Is 47 right?"},
		{"the copy's note removed", func(e bothEditor) error { return e.SetNote("Copy", 1, 1, "", "a") }, was + "; Copy!B3 Is 47 right?"},
		{"a note on another sheet", func(e bothEditor) error {
			if _, _, err := e.(interface {
				EnsureSheet(string) (string, bool, error)
			}).EnsureSheet("New"); err != nil {
				return err
			}
			return e.SetNote("New", 2, 2, "third", "a")
		}, was + "; Copy!A1 Names as entered; Copy!B3 Is 47 right?; New!B2 third"},
	}
	for _, how := range []string{"copied", "shared by an older sheets", "copied in the same session", "another sheetId"} {
		for _, ed := range edits {
			t.Run(how+"/"+ed.name, func(t *testing.T) {
				inEditors(t, func(t *testing.T, open func(string) bothEditor) {
					path := copyOfFile(t, "testdata/threads.xlsx")
					if how == "another sheetId" {
						rewriteParts(t, path, func(name string, b []byte) []byte {
							return bytes.Replace(b, []byte(`sheetId="1"`), []byte(`sheetId="7"`), 1)
						})
					}
					e := open(path)
					_, err := e.CopySheet("Data", "Copy")
					must(t, err)
					if how != "copied in the same session" {
						must(t, e.Save(false))
						validPackage(t, path)
						if how == "shared by an older sheets" {
							sharedAgain(t, path)
						}
						e = open(path)
					}
					must(t, ed.fn(e))
					must(t, e.Save(false))
					validPackage(t, path)
					drawingsBound(t, path)
					want := strings.Split(ed.want, "; ")
					slices.Sort(want)
					if got := notesOn(t, path); got != strings.Join(want, "; ") {
						t.Errorf("notes: %s\nwant   %s", got, strings.Join(want, "; "))
					}
					// Each thread by an id of its own, which its note names.
					data, err := os.ReadFile(path)
					must(t, err)
					ps, err := parts(data)
					must(t, err)
					ids, notes := map[string]bool{}, 0
					for name, b := range ps {
						if strings.HasPrefix(name, "xl/threadedComments/") {
							for _, m := range threadID.FindAllSubmatch(b, -1) {
								if ids[string(m[1])] {
									t.Errorf("two threads have the id %s", m[1])
								}
								ids[string(m[1])] = true
							}
						}
					}
					for name, b := range ps {
						if strings.HasPrefix(name, "xl/comments") {
							for _, m := range regexp.MustCompile(`tc=(\{[^}]*\})`).FindAllSubmatch(b, -1) {
								notes++
								if !ids[string(m[1])] {
									t.Errorf("%s names the thread %s, which there is none of", name, m[1])
								}
							}
						}
					}
					if len(ids) != 4 || notes != 2 {
						t.Errorf("%d comments in threads and %d notes for them, want 4 and 2", len(ids), notes)
					}
				})
			})
		}
	}
}

// TestSameEditSameFile: the same edit on the same bytes saves the same file,
// byte for byte. A map ranged over gives another order most times, so a few
// runs see it.
func TestSameEditSameFile(t *testing.T) {
	start := filepath.Join(t.TempDir(), "start.xlsx")
	ed, err := OpenEditor(start, true)
	must(t, err)
	_, _, err = ed.EnsureSheet("Data")
	must(t, err)
	for i, v := range []string{"Pear", "Fig", "Lime", "Kiwi"} {
		must(t, ed.Set("Data", i+2, 1, input.Value{Kind: grid.Text, Text: v}))
		must(t, ed.Set("Data", i+2, 2, input.Value{Kind: grid.Number, Num: float64(i + 1)}))
	}
	must(t, ed.Set("Data", 2, 8, input.Value{Formula: "UPPER(A2:A4)"}))
	must(t, ed.Set("Data", 2, 10, input.Value{Formula: "B2:B4*2"}))
	must(t, ed.Save(false))
	change(t, start, func(e *Editor) {
		_, err := e.Validate("Data", rng("A2:D9"), ValidationRule{Words: []string{"whole", "between", "0", "and", "10"}})
		must(t, err)
	})
	text := func(p, ref string) string {
		wb, err := Read(p)
		must(t, err)
		r := rng(ref)
		var out []string
		for row := r.R1; row <= r.R2; row++ {
			for col := r.C1; col <= r.C2; col++ {
				c := wb.Sheet("Data").Get(row, col)
				out = append(out, strings.TrimSpace(grid.Display(&c, grid.Format{}, false)+map[bool]string{true: "=" + c.Formula}[c.Formula != ""]))
			}
		}
		return strings.Join(out, "|")
	}
	cases := []struct {
		name string
		fn   func(e bothEditor) error
		at   string
		want string
	}{
		{"a paste over an array", func(e bothEditor) error {
			_, err := e.CopyRange("Data", rng("A2:A4"), "Data", rng("H2"), CopyOptions{})
			return err
		}, "H2:H4", "Pear|Fig|Lime"},
		{"a move over an array", func(e bothEditor) error {
			_, err := e.MoveRange("Data", rng("A2:A5"), "Data", rng("H2"))
			return err
		}, "H2:H5", "Pear|Fig|Lime|Kiwi"},
		{"two arrays that meet", func(e bothEditor) error {
			if err := e.Set("Data", 12, 4, input.Value{Formula: "SEQUENCE(1,3)"}); err != nil {
				return err
			}
			return e.Set("Data", 10, 5, input.Value{Formula: `A2:A4&"!"`})
		}, "D12:F12", "1=SEQUENCE(1,3)|2|3"},
		{"a paste into a validation", func(e bothEditor) error {
			_, err := e.CopyRange("Data", rng("A9"), "Data", rng("B4"), CopyOptions{})
			return err
		}, "B4", ""},
		{"cells cleared", func(e bothEditor) error {
			_, err := e.ClearRange("Data", rng("H2:J4"), ClearWhat{Contents: true, Formats: true, Notes: true, Links: true})
			return err
		}, "H2:J2", "||"},
	}
	for _, c := range cases {
		t.Run(c.name, func(t *testing.T) {
			inEditors(t, func(t *testing.T, open func(string) bothEditor) {
				var first []byte
				for i := range 12 {
					path := copyOfFile(t, start)
					e := open(path)
					must(t, c.fn(e))
					must(t, e.Save(false))
					b, err := os.ReadFile(path)
					must(t, err)
					if got := text(path, c.at); got != c.want {
						t.Fatalf("run %d: %s holds %s, want %s", i+1, c.at, got, c.want)
					}
					if first == nil {
						first = b
					} else if !bytes.Equal(first, b) {
						t.Fatalf("run %d saved another file than the first", i+1)
					}
				}
			})
		})
	}
}

// TestStylesNumberedAlike: values typed under a look recorded for cells that were not there
// get styles of their own, one for each edge, numbered the same on every run.
func TestStylesNumberedAlike(t *testing.T) {
	start := budget(t)
	change(t, start, func(e *Editor) {
		_, _, err := e.EnsureSheet("Blank")
		must(t, err)
		_, err = e.Style("Blank", rng("A1:XFD3"), look(t, "border=inner"))
		must(t, err)
	})
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		var first []byte
		for i := range 12 {
			path := copyOfFile(t, start)
			e := open(path)
			for n, cell := range []string{"A1", "B1", "C1", "A2", "B2", "C2"} {
				r := rng(cell)
				must(t, e.Set("Blank", r.R1, r.C1, input.Value{Kind: grid.Number, Num: float64(n)}))
			}
			must(t, e.Save(false))
			b, err := os.ReadFile(path)
			must(t, err)
			if first == nil {
				first = b
			} else if !bytes.Equal(first, b) {
				t.Fatalf("run %d saved another file than the first", i+1)
			}
		}
	})
}

// TestResultsSeenAreStored: a result sheets worked out to show or sort by is
// not one the file stores, so an edit stores it like any other missing one,
// whatever a command looked at first.
func TestResultsSeenAreStored(t *testing.T) {
	for _, stale := range []string{"", "<v>0</v>"} {
		t.Run("stored "+stale, func(t *testing.T) {
			saved := map[string]string{}
			inEditors(t, func(t *testing.T, open func(string) bothEditor) {
				path := writeBook(t, [][]string{{"Name", "Score", "Twice"}, {"Cy", "9", "=B2*2"}, {"Ada", "4", "=B3*2"}, {"Bob", "8", "=B4*2"}, {"", "", ""}, {"Apart", "=SUM(E1:E2)+21", ""}})
				rewriteParts(t, path, func(name string, b []byte) []byte {
					switch {
					case name == "docProps/custom.xml":
						return bytes.Replace(b, []byte(stampNow), []byte("v0 "), 1)
					case strings.HasPrefix(name, "xl/worksheets/sheet"):
						return regexp.MustCompile(`</f><v>[^<]*</v>`).ReplaceAll(b, []byte("</f>"+stale))
					}
					return b
				})
				e := open(path)
				wb := e.Workbook()
				s := wb.Sheets[0]
				s.Each(s.Used(), func(row, col int, _ *grid.Cell) { wb.Value(s, row, col) })
				_, err := e.SortRange(s.Name, rng("A2:C4"), []SortKey{{Col: 1}})
				must(t, err)
				must(t, e.Save(false))
				x := sheetXML(t, path, "xl/worksheets/sheet1.xml")
				if !regexp.MustCompile(`<c r="B6"[^>]*><f>SUM\(E1:E2\)\+21</f><v>21</v>`).MatchString(x) {
					t.Errorf("B6's result is not stored: %s", x)
				}
				saved[t.Name()] = strings.Join(regexp.MustCompile(`</f>(<v>[^<]*</v>)?`).FindAllString(x, -1), "")
			})
			var all []string
			for _, v := range saved {
				all = append(all, v)
			}
			if all[0] != all[1] {
				t.Errorf("the editors store other results: %q", all)
			}
		})
	}
}

var escapeTexts = []string{
	"_x005F_x0041_", "_x0041_", "_x0041_x0042_x0043_", "__x0041__", "_x005f_", "_x0041", "_x00zz_",
	"ctl\x01x", "_x0041\x01", "\x1f_x0001_", "_x0041\nb", "a\tb", "Å_xD83D_日", "_x0041_ & <tag>",
}

func TestEscapesReadBackAsTyped(t *testing.T) {
	for _, text := range escapeTexts {
		if got := grid.UnescapedText(grid.EscapedText(text)); got != text {
			t.Errorf("%q is escaped as %q, which reads as %q", text, grid.EscapedText(text), got)
		}
	}
	// What was escaped right stays as it was.
	for in, want := range map[string]string{"_x0041_": "_x005F_x0041_", "a_b": "a_b", "x\x01": "x_x0001_", "_x005F_x0041_": "_x005F_x005F_x005F_x0041_"} {
		if got := grid.EscapedText(in); got != want {
			t.Errorf("grid.EscapedText(%q) = %q, want %q", in, got, want)
		}
	}
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		path := writeBook(t, [][]string{{"Name", "Shown"}, {"a", `=A2&"-x"`}})
		for _, text := range escapeTexts {
			e := open(path)
			sheet := e.Workbook().Sheets[0].Name
			must(t, e.Set(sheet, 2, 1, input.Value{Kind: grid.Text, Text: text}))
			must(t, e.Save(false))
			validPackage(t, path)
			wb, err := Read(path)
			must(t, err)
			if got := wb.Sheets[0].Get(2, 1).Text; got != text {
				t.Errorf("typed %q, the cell holds %q", text, got)
			}
			if c := wb.Sheets[0].Get(2, 2); c.Pending || c.Text != text+"-x" {
				t.Errorf("typed %q, the formula reading it stores %q (pending %v)", text, c.Text, c.Pending)
			}
		}
	})
}

// TestEscapesTypedTogether: texts typed in one edit, one another's escaped
// form among them, keep apart, in whatever order. excelize files a shared
// string under its text escaped once more, and took the second of these for
// the first (long mode, sequence 712220100067).
func TestEscapesTypedTogether(t *testing.T) {
	texts := append([]string{"_x0041_", "_x005F_x0041_", "_x005F_x005F_x005F_x0041_"}, escapeTexts...)
	for i := range 3 {
		texts = append(texts, grid.EscapedText(texts[i]), grid.EscapedText(grid.EscapedText(texts[i])))
	}
	back := slices.Clone(texts)
	slices.Reverse(back)
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, order := range [][]string{texts, back} {
			path := writeBook(t, [][]string{{"Name"}})
			// Twice: the second edit finds the first's strings in the file.
			for col := 1; col <= 2; col++ {
				e := open(path)
				sheet := e.Workbook().Sheets[0].Name
				for i, text := range order {
					must(t, e.Set(sheet, 2+i, col, input.Value{Kind: grid.Text, Text: text}))
				}
				must(t, e.Save(false))
				validPackage(t, path)
				wb, err := Read(path)
				must(t, err)
				for c := 1; c <= col; c++ {
					for i, text := range order {
						if got := wb.Sheets[0].Get(2+i, c).Text; got != text {
							t.Errorf("typed %q among others, the cell holds %q", text, got)
						}
					}
				}
			}
		}
	})
}

func TestTableHeaderReadsBackAsTyped(t *testing.T) {
	name := regexp.MustCompile(`<tableColumn\b[^>]*\sname="([^"]*)"`)
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, text := range escapeTexts {
			path := copyOfFile(t, "testdata/tables.xlsx")
			e := open(path)
			must(t, e.Set("Sales", 1, 2, input.Value{Kind: grid.Text, Text: text}))
			must(t, e.Set("Sales", 9, 1, input.Value{Formula: "SUM(SalesT[Price])"}))
			must(t, e.Save(false))
			validPackage(t, path)
			wb, err := Read(path)
			must(t, err)
			s := wb.Sheet("Sales")
			// Excel keeps no control character in a table's header.
			want := strings.NewReplacer("\x01", "\uFFFD", "\x1f", "\uFFFD").Replace(text)
			if got := s.Get(1, 2).Text; got != want {
				t.Errorf("typed %q, the header holds %q, want %q", text, got, want)
			}
			if got := s.Tables[0].Columns[1]; got != want {
				t.Errorf("typed %q, the table's column is %q, want %q", text, got, want)
			}
			data, err := os.ReadFile(path)
			must(t, err)
			ps, err := parts(data)
			must(t, err)
			for part, b := range ps {
				if strings.HasPrefix(part, "xl/tables/") {
					if m := name.FindAllSubmatch(b, -1); strings.ContainsFunc(string(m[1][1]), func(r rune) bool { return r < 0x20 }) {
						t.Errorf("%q is in the table's part raw: %q", text, m[1][1])
					}
				}
			}
			// Saved again with nothing about the header changed, the column
			// keeps its name: no rename.
			e = open(path)
			must(t, e.Set("Sales", 12, 1, input.Value{Kind: grid.Text, Text: "x"}))
			must(t, e.Set("Sales", 2, 2, input.Value{Kind: grid.Number, Num: 1000}))
			must(t, e.Save(false))
			if w := fmt.Sprint(e.(interface{ Warnings() []string }).Warnings()); strings.Contains(w, "renamed") {
				t.Errorf("%q: renamed again: %s", text, w)
			}
			// E2, =SUM(SalesT[Units]) in the file, followed the rename: it
			// still reads the column.
			wb, err = Read(path)
			must(t, err)
			if c := wb.Sheet("Sales").Get(2, 5); c.Pending || c.Num != 1009 || strings.Contains(c.Formula, "Units") {
				t.Errorf("%q: the formula over the renamed column is =%s, %v (pending %v), want 1009", text, c.Formula, c.Num, c.Pending)
			}
		}
	})
}
