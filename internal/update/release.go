package update

import (
	"fmt"
	"regexp"
	"strings"
	"time"
)

// FileName is the file of a release that says which version it is. It has a line, or two:
//
//	v0.1.2 2027-01-05 ordinary
//	v0.1.1 2027-01-03 damage
//
// The first is the release itself: its version, its day, and whether it mends something that
// could damage a file (damage) or not (ordinary). The second stands there where it does not:
// the newest release before it that did, so that who has an older one still is told so.
const FileName = "latest.txt"

// fileMost is the most bytes it may have: two lines of the longest version.
const fileMost = 100

// A Latest is what the file says.
type Latest struct {
	Version Version
	Date    string  // 2027-01-05
	Mended  Version // the newest that mends something that could damage files; none: the zero Version
	since   string  // its date
}

var fileLine = regexp.MustCompile(`^(v[0-9.]{5,20}) ([0-9]{4}-[0-9]{2}-[0-9]{2}) (ordinary|damage)$`)

// ParseFile reads the file, and takes nothing that is not written just so.
func ParseFile(data []byte) (l Latest, ok bool) {
	text, whole := strings.CutSuffix(string(data), "\n")
	lines := strings.Split(text, "\n")
	if !whole || len(data) > fileMost || len(lines) > 2 {
		return Latest{}, false
	}
	for i, line := range lines {
		m := fileLine.FindStringSubmatch(line)
		if m == nil {
			return Latest{}, false
		}
		v, is := ParseVersion(m[1])
		if _, err := time.Parse(time.DateOnly, m[2]); err != nil || !is || !v.Released() {
			return Latest{}, false
		}
		damage := m[3] == "damage"
		switch {
		case i == 0:
			l.Version, l.Date = v, m[2]
		case !damage || l.Mended.text != "" || !v.Before(l.Version):
			return Latest{}, false
		}
		if damage {
			l.Mended, l.since = v, m[2]
		}
	}
	return l, true
}

// File is the file that says so.
func (l Latest) File() []byte {
	if l.Mended == l.Version {
		return fmt.Appendf(nil, "%s %s damage\n", l.Version, l.Date)
	}
	out := fmt.Appendf(nil, "%s %s ordinary\n", l.Version, l.Date)
	if l.Mended.text != "" {
		out = fmt.Appendf(out, "%s %s damage\n", l.Mended, l.since)
	}
	return out
}

// Next is what the file of the next release says, made from that of the one before (the zero
// Latest for the first).
func (l Latest) Next(version, date string, damage bool) (Latest, error) {
	v, ok := ParseVersion(version)
	if !ok || !v.Released() {
		return Latest{}, fmt.Errorf("%q is not the version of a release, like v0.1.2", version)
	}
	if _, err := time.Parse(time.DateOnly, date); err != nil {
		return Latest{}, fmt.Errorf("%q is not a date, like 2027-01-05", date)
	}
	if l.Version.text != "" && !l.Version.Before(v) {
		return Latest{}, fmt.Errorf("%s does not come after %s, the release before", v, l.Version)
	}
	n := Latest{Version: v, Date: date, Mended: l.Mended, since: l.since}
	if damage {
		n.Mended, n.since = v, date
	}
	return n, nil
}

// NewerThan tells whether who has a version should hear of this one.
func (l Latest) NewerThan(have Version) bool { return l.Version.text != "" && have.Before(l.Version) }

// Mends tells whether one that came after the version they have mended something that could
// damage files.
func (l Latest) Mends(have Version) bool { return l.Mended.text != "" && have.Before(l.Mended) }
