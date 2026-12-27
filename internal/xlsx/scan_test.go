package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"io/fs"
	"math/rand/v2"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// tokens lists what a scanner reads, and how it ends.
func tokens(s *scanner) (list []string, err error) {
	for {
		if err = s.next(); err != nil {
			return list, err
		}
		switch s.kind {
		case startToken:
			t := "<" + string(s.qualified) + " " + string(s.name)
			for _, a := range s.attrs {
				t += fmt.Sprintf(" %v:%s=%q", a.prefixed, a.name, a.value)
			}
			list = append(list, t)
		case endToken:
			list = append(list, "/"+string(s.qualified)+" "+string(s.name))
		case textToken:
			list = append(list, fmt.Sprintf("%q", s.text))
		}
	}
}

// against holds the scanner to encoding/xml over one text, read through a
// buffer that starts small. It tells whether the scanner took it as plain.
func against(t *testing.T, text []byte, buffer int) bool {
	t.Helper()
	got, err := tokens(&scanner{r: bytes.NewReader(text), buf: make([]byte, buffer)})
	if err == errOdd {
		return false
	}
	want, wantErr := tokens(&scanner{dec: xml.NewDecoder(bytes.NewReader(text))})
	if err != io.EOF || wantErr != io.EOF {
		t.Fatalf("scanner ends with %v, encoding/xml with %v\n%.2000q", err, wantErr, text)
	}
	for i := range max(len(got), len(want)) {
		if i >= len(got) || i >= len(want) || got[i] != want[i] {
			t.Fatalf("token %d differs\n got %.300q\nwant %.300q\n%.2000q", i, got[min(i, len(got)):], want[min(i, len(want)):], text)
		}
	}
	return true
}

// The sheets and shared strings of every test workbook, whoever wrote it:
// all plain, and read as encoding/xml reads them.
func TestScanWorkbooks(t *testing.T) {
	parts, odd := 0, 0
	for _, root := range []string{"testdata", "../cli/testdata", "../../cmd/sheets/testdata"} {
		filepath.WalkDir(root, func(name string, d fs.DirEntry, err error) error {
			if err != nil || !strings.HasSuffix(name, ".xlsx") {
				return nil
			}
			data, err := os.ReadFile(name)
			if err != nil {
				t.Fatal(err)
			}
			z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
			if err != nil {
				return nil
			}
			for _, f := range z.File {
				if !strings.Contains(f.Name, "worksheets/sheet") && !strings.HasSuffix(strings.ToLower(f.Name), "sharedstrings.xml") {
					continue
				}
				r, err := f.Open()
				if err != nil {
					continue
				}
				text, err := io.ReadAll(r)
				r.Close()
				if err != nil {
					continue
				}
				if parts++; !against(t, text, 1+parts%5000) {
					t.Logf("odd: %s %s", name, f.Name)
					odd++
				}
			}
			return nil
		})
	}
	t.Logf("%d parts, %d odd", parts, odd)
	if parts < 150 || odd*50 > parts {
		t.Errorf("%d of %d parts are not plain to the scanner", odd, parts)
	}
}

// Pieces put together at random, most of them wrong somewhere: what the
// scanner takes reads as encoding/xml has it.
func TestScanAnything(t *testing.T) {
	pieces := []string{
		`<sheetData><row r="2"/><row r="2"/></sheetData>`, `<x:row x:r="1"></y:row>`, `<worksheet></oops>`,
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`, `<?xml version='1.0'?>`, `<?xml version="1.1"?>`, `<?xml version="1.0" encoding="latin1"?>`, `<?pi x?>`,
		"\r\n", "\n", "\r", " ", "\t", "\ufeff", "\x00", "\x01", "\x7f", "\xff", "\xc3", "é", "売", "\ufffe", "\ufffd", "😀",
		`<row r="1">`, `<row r='1' >`, `</row>`, `</row >`, `</ row>`, `<c r="A1" t="s">`, `<c r="A1"/>`, `<c r = "A1"/>`, `<c r="A1" / >`, `<c r="1"s="2">`, `<c r>`, `<c r=1>`, `<c `, `</c>`,
		`<x:c xmlns:x="u" x:r="B2">`, `</x:c>`, `<a:b:c>`, `<:a>`, `<a:>`, `<1a>`, `<é>`, `<a.b-c_1 d="e"/>`, `<v>`, `</v>`, `12.5`, `text`, `&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;`, `&#65;`, `&#x41;`, `&#13;`, `&#0;`, `&#xD800;`, `&#xFFFFFFFFFF;`, `&#;`, `&#x;`, `&nbsp;`, `&`, `&amp`, `;`,
		`]]>`, `]]`, `]`, `>`, `<`, `<!-- a -->`, `<![CDATA[x<y]]>`, `<!DOCTYPE a>`, `"`, `'`, `=`, `<t xml:space="preserve"> a </t>`, `<f a="&amp;&#10;]" b="<">`, `<f a="x&#9;y" b='"'>`, "<f a=\"1\r\n2\">", "<f a=\"\x02\">", "<f\r\na=\"1\"\tb=\"2\">",
	}
	rounds, plain := 60000, 0
	r := rand.New(rand.NewPCG(1, 2))
	for range rounds {
		var b strings.Builder
		for range 1 + r.IntN(6) {
			b.WriteString(pieces[r.IntN(len(pieces))])
		}
		text := []byte(b.String())
		if r.IntN(4) == 0 {
			text = text[:r.IntN(len(text)+1)]
		}
		if against(t, text, 1+r.IntN(40)) {
			plain++
		}
	}
	if plain < rounds/20 {
		t.Errorf("only %d of %d were plain: this tests little", plain, rounds)
	}
}
