// Package update tells of a new version of sheets, and puts it in the place of the one that
// runs. Once a day a small file is read from the latest release (Look), by a process of its
// own that nobody waits for; what it said is kept in the cache folder, and a later command
// says it in one line (Line). Every word shown is built in here: of what a server answers
// only a version, a date and a kind are taken, and anything else is silence. docs/updates.md
// says it for people.
package update

import (
	"cmp"
	"regexp"
	"strconv"
	"strings"
)

// A Version is one as Go and the releases write it: v0.1.2, v0.1.1-0.20270101151447-1529a731b4b7.
type Version struct {
	text string
	n    [3]int
	more string // what follows the numbers: of a build that is not a release
}

var versionWords = regexp.MustCompile(`^v(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})([-+][0-9A-Za-z.+-]{1,80})?$`)

// ParseVersion reads a version; false for what is none ("dev").
func ParseVersion(s string) (v Version, ok bool) {
	m := versionWords.FindStringSubmatch(s)
	if m == nil {
		return v, false
	}
	v = Version{text: s, more: m[4]}
	for i := range v.n {
		v.n[i], _ = strconv.Atoi(m[i+1])
	}
	return v, true
}

func (v Version) String() string { return v.text }

// Released tells a release from what was built from a checkout or of a branch.
func (v Version) Released() bool { return v.text != "" && v.more == "" }

// Before tells whether v is older than w. v0.1.1-0.2027… comes after v0.1.0 and before
// v0.1.1; two of those go by their date, which stands first in them. What only follows a +
// (v0.1.0+dirty) is that version.
func (v Version) Before(w Version) bool {
	for i := range v.n {
		if c := cmp.Compare(v.n[i], w.n[i]); c != 0 {
			return c < 0
		}
	}
	a, b := v.pre(), w.pre()
	switch {
	case a == "" || b == "":
		return a != "" && b == ""
	}
	return a < b
}

func (v Version) pre() string {
	pre, _, _ := strings.Cut(v.more, "+")
	return pre
}
