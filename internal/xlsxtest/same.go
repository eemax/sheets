package xlsxtest

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"regexp"
	"slices"
	"strings"
)

// SameParts compares two files part by part: a workbook made anew says when, and
// its zip then differs.
func SameParts(a, b []byte) error {
	if bytes.Equal(a, b) {
		return nil
	}
	x, err := zip.NewReader(bytes.NewReader(a), int64(len(a)))
	if err != nil {
		return fmt.Errorf("the file is another one: %d bytes, %d held", len(a), len(b))
	}
	y, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		return err
	}
	if len(x.File) != len(y.File) {
		return fmt.Errorf("the file has %d parts, %d held", len(x.File), len(y.File))
	}
	for i, f := range x.File {
		g := y.File[i]
		if f.Name != g.Name {
			return fmt.Errorf("part %d is %s, held %s", i, f.Name, g.Name)
		}
		p, q := content(f), content(g)
		if loose(f.Name, p) != loose(f.Name, q) {
			at := 0
			for at < len(p) && at < len(q) && p[at] == q[at] {
				at++
			}
			from := max(at-80, 0)
			return fmt.Errorf("%s is another one:\n%.200s\nheld\n%.200s", f.Name, p[from:], q[from:])
		}
	}
	return nil
}

var times = regexp.MustCompile(`\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ|v2 [0-9a-f]{64}`) // and the print of the results, which counts the strings

// loose leaves out what differs from one run to the next, on disk too: the
// order of the package's types, and of the shared strings (what the cells hold
// is for the caller to compare).
func loose(part, s string) string {
	switch {
	case part == "[Content_Types].xml":
		types := strings.Split(s, "<")
		slices.Sort(types)
		s = strings.Join(types, "<")
	case part == "xl/sharedStrings.xml":
		return ""
	case strings.HasPrefix(part, "xl/worksheets/"):
		s = shared.ReplaceAllString(s, "")
	}
	return times.ReplaceAllString(s, "")
}

var shared = regexp.MustCompile(`t="s"><v>\d+`)

func content(f *zip.File) string {
	r, err := f.Open()
	if err != nil {
		return err.Error()
	}
	defer r.Close()
	b, err := io.ReadAll(r)
	if err != nil {
		return err.Error()
	}
	return string(b)
}
