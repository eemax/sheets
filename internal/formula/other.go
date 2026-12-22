package formula

import "strings"

// otherBook finds a reference into another workbook starting at ts[i] and
// returns the index of its last token. Files write one with the number of
// the workbook in brackets:
//
//	[1]Sheet!A1, '[1]My sheet'!A1:B2   cells
//	[1]Sheet!Rate, [1]!Rate            a name
//	[1]!Sales[Units]                   a table's column
//
// and a person with its name ([Book.xlsx]Sheet!A1). What follows the
// exclamation mark is the other workbook's: a name or table there is none of
// this workbook's, though one here has the same name. [0]! is this workbook
// itself. A reference to cells ends at its sheet, so that the cells are read
// as any (Refs leaves them out).
func otherBook(ts []token, i int) (int, bool) {
	t := ts[i].text
	at := -1 // the exclamation mark
	switch {
	case strings.HasPrefix(t, "'") && strings.Contains(t, "["):
		at = i + 1
	case strings.HasPrefix(t, "[") && t != "[0]" && i+1 < len(ts) && (i == 0 || !ts[i-1].word):
		at = i + 1
		if ts[i+1].word {
			at = i + 2
		}
	}
	if at < 0 || at >= len(ts) || ts[at].text != "!" {
		return i, false
	}
	if at+1 >= len(ts) || !ts[at+1].word {
		return at, true
	}
	if at+2 < len(ts) && strings.HasPrefix(ts[at+2].text, "[") {
		return at + 2, true
	}
	if p, ok := parseRef(ts[at+1].text); ok && (p.kind == cellRef || at+2 < len(ts) && ts[at+2].text == ":") {
		return at, true
	}
	return at + 1, true
}
