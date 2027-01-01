package sheets

import (
	"context"
	"fmt"

	"github.com/eemax/sheets/internal/update"
)

// A Release is a version that came after one somebody has.
type Release struct {
	Version string // v0.1.2
	Date    string // 2027-01-05
	// Damage tells that it, or one between the two, mended something that could damage files.
	Damage bool
}

// NewerRelease tells of a release newer than have ("v0.1.0"), nil where there is none. It
// reads one small file, over https and without a word of who asks: at from, or where sheets
// keeps its own for "". A program with releases of its own puts such a file (latest.txt,
// docs/updates.md) among them and gives its address. Nothing else a server says comes back:
// an error is in words of this package.
//
// It waits for the answer, for as long as ctx allows. How often to ask, and whether a person
// wants it, is the program's to see to. sheets itself asks once a day, on the command line
// only: nothing a Workbook does asks anything.
func NewerRelease(ctx context.Context, from, have string) (*Release, error) {
	v, ok := update.ParseVersion(have)
	if !ok {
		return nil, fmt.Errorf("%q is no version, like v0.1.0", have)
	}
	l, err := update.Read(ctx, from)
	if err != nil {
		return nil, fmt.Errorf("could not look for a new version: %w", err)
	}
	if !l.NewerThan(v) {
		return nil, nil
	}
	return &Release{Version: l.Version.String(), Date: l.Date, Damage: l.Mends(v)}, nil
}
