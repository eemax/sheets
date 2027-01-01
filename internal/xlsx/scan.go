package xlsx

import (
	"bytes"
	"encoding/xml"
	"errors"
	"io"
	"strconv"
	"strings"
	"unicode/utf8"
)

// scanner reads the XML of a sheet or of the shared strings: elements,
// their attributes and text, a buffer at a time. It knows the plain XML
// that programs writing workbooks write and no more. What it does not know
// (a comment, a CDATA section, an entity of a file's own, anything that is
// not well formed) is errOdd, and the part is then read from its start with
// encoding/xml, which decides: see readPart. So a file reads, or fails to,
// as encoding/xml has it, only sooner.
type scanner struct {
	torn  bool // see grid.Workbook.Torn
	tags  []string
	depth int

	r        io.Reader
	buf      []byte
	pos, end int
	readErr  error
	start    int // of the token just read, or being read: it is held whole

	// The token just read. The slices hold until the next one.
	kind      token
	name      []byte // of a start or end element, without its prefix
	qualified []byte // the same, with its prefix, for matching end tags
	attrs     []scanAttr
	text      []byte
	// closing: the element just read closed itself (<c/>), so its end comes
	// next.
	closing bool
	// respelled: an element was met that is well written, and otherwise than Excel
	// writes it: a value in single quotes, a line end before an attribute, a blank in an end tag, a bare > in a value.
	respelled bool
	spare     []byte // texts with something to replace in them

	dec *xml.Decoder // reads instead, for a part with something odd in it
	tok xml.Token    // the token as dec gives it
}

type token uint8

const (
	noToken token = iota
	startToken
	endToken
	textToken
)

type scanAttr struct {
	prefix      []byte
	prefixed    bool
	name, value []byte
}

var errOdd = errors.New("not plain XML")

// maxToken is as long as one text or tag may be: a cell holds 32,767
// characters.
const maxToken = 64 << 20

var errHuge = errors.New("the file is damaged, or made to fill memory: it holds one text of more than 64 MB")

// readPart runs read over a part, and once more with encoding/xml where the
// scanner met something it does not know; read starts from nothing each
// time.
func (p *pkg) readPart(name string, read func(*scanner) error) error {
	for _, plain := range []bool{true, false} {
		r, err := p.open(name)
		if err != nil {
			return err
		}
		s := &scanner{r: r}
		if !plain {
			s.dec = xml.NewDecoder(r)
		} else if f := p.files[strings.ToLower(strings.TrimPrefix(name, "/"))]; f != nil && f.UncompressedSize64 > 1<<20 {
			err = func() error {
				a := readAhead(r)
				defer a.Close()
				s.r = a
				return read(s)
			}()
			r.Close()
			if err != errOdd {
				return err
			}
			continue
		}
		err = read(s)
		r.Close()
		if err != errOdd {
			return err
		}
	}
	return errOdd // never: encoding/xml finds nothing odd
}

// attr is the value of an attribute, nil when the element has none.
func (s *scanner) attr(name string) []byte {
	for i := range s.attrs {
		if string(s.attrs[i].name) == name {
			return s.attrs[i].value
		}
	}
	return nil
}

// next reads a token into s; io.EOF ends the part.
func (s *scanner) next() error {
	if s.dec != nil {
		return s.decode()
	}
	s.start = s.pos
	if s.closing {
		s.closing, s.kind = false, endToken
		return nil
	}
	for {
		if s.pos < s.end {
			var n int
			if s.buf[s.pos] == '<' {
				n = s.tag(s.buf[s.pos:s.end])
			} else {
				n = s.chars(s.buf[s.pos:s.end])
			}
			if n < 0 {
				return errOdd
			}
			if n > 0 {
				s.pos += n
				if s.kind == noToken { // the declaration, which goes with what follows
					continue
				}
				return nil
			}
		}
		// The token goes on past what is held.
		if s.full() {
			return errHuge
		}
		if s.readErr != nil {
			if s.readErr == io.EOF && s.pos == s.end {
				return io.EOF
			}
			return errOdd // cut off, or the file cannot be read
		}
		s.fill()
	}
}

// raw is the token just read as it stands in the part; nothing for the end of
// an element that closed itself.
func (s *scanner) raw() []byte { return s.buf[s.start:s.pos] }

// full tells that what is being read is longer than it may be.
func (s *scanner) full() bool {
	return s.start == 0 && s.end == len(s.buf) && len(s.buf) >= maxToken
}

// fill reads on, keeping what is held from start.
func (s *scanner) fill() {
	if s.start > 0 {
		copy(s.buf, s.buf[s.start:s.end])
		s.start, s.pos, s.end = 0, s.pos-s.start, s.end-s.start
	}
	if s.end == len(s.buf) {
		size := 2 * len(s.buf)
		if size == 0 {
			size = 64 << 10
		}
		buf := make([]byte, size)
		copy(buf, s.buf[:s.end])
		s.buf = buf
	}
	// Full each time: a long text is then looked over a few times, not once
	// for every bit of it that comes.
	n, err := io.ReadFull(s.r, s.buf[s.end:])
	if s.end += n; err == io.ErrUnexpectedEOF {
		err = io.EOF
	}
	s.readErr = err
}

// What a byte is to the scanner.
const (
	textPlain  = 1 << iota // stands for itself in text and in values
	nameFirst              // may start a name
	nameLetter             // may stand in one
	blank
)

var classes = func() (t [256]uint8) {
	for c := 0x20; c < 0x80; c++ {
		t[c] = textPlain
	}
	t['&'], t['<'], t[']'] = 0, 0, 0
	t['\t'], t['\n'] = textPlain|blank, textPlain|blank
	t[' '] |= blank
	t['\r'] |= blank
	for c := 'a'; c <= 'z'; c++ {
		t[c] |= nameFirst | nameLetter
		t[c-'a'+'A'] |= nameFirst | nameLetter
	}
	t['_'] |= nameFirst | nameLetter
	for _, c := range "0123456789-." {
		t[c] |= nameLetter
	}
	return
}()

// chars reads the text up to the next tag: its length, 0 when it goes on
// past b, less than 0 when it is odd.
func (s *scanner) chars(b []byte) int {
	i, plain := 0, true
	for ; i < len(b); i++ {
		if classes[b[i]]&textPlain != 0 {
			continue
		}
		if b[i] == '<' {
			break
		}
		plain = false
	}
	if i == len(b) && s.readErr == nil {
		return 0
	}
	s.kind, s.text = textToken, b[:i]
	if !plain {
		var ok bool
		if s.spare, ok = plainText(s.spare[:0], b[:i]); !ok {
			return -1
		}
		s.text = s.spare
	}
	return i
}

// tag reads the tag at the start of b, as chars does text.
func (s *scanner) tag(b []byte) int {
	if len(b) < 2 {
		return 0
	}
	switch b[1] {
	case '?':
		if len(b) < 4 { // <?> is none, and as short
			return 0
		}
		return s.instruction(b)
	case '/':
		n := s.word(b[2:])
		if n <= 0 {
			return n
		}
		i := blanks(b, 2+n)
		if i == len(b) {
			return 0
		}
		if b[i] != '>' {
			return -1
		}
		s.respelled = s.respelled || i > 2+n
		s.kind, s.qualified = endToken, b[2:2+n]
		return i + 1
	}
	n := s.word(b[1:])
	if n <= 0 {
		return n
	}
	name := s.name
	s.qualified = b[1 : 1+n]
	i := 1 + n
	s.attrs = s.attrs[:0]
	for {
		from := i
		if i = blanks(b, i); i == len(b) {
			return 0
		}
		switch b[i] {
		case '>':
			s.kind, s.name = startToken, name
			return i + 1
		case '/':
			if i+1 == len(b) {
				return 0
			}
			if b[i+1] != '>' {
				return -1
			}
			s.kind, s.name, s.closing = startToken, name, true
			return i + 2
		}
		if from == i {
			return -1 // no space before an attribute
		}
		odd := i > from+1 || b[from] != ' '
		n := s.word(b[i:])
		if n <= 0 {
			return n
		}
		a := scanAttr{name: s.name, prefixed: len(s.name) < n}
		if a.prefixed {
			a.prefix = b[i : i+n-len(s.name)-1]
		}
		i += n
		if i+1 >= len(b) {
			return 0
		}
		quote := b[i+1]
		if b[i] != '=' || quote != '"' && quote != '\'' {
			return -1
		}
		if odd || quote != '"' { // the root names its namespaces on lines of their own
			s.respelled = s.respelled || string(name) != "worksheet" && string(name) != "workbook"
		}
		i += 2
		at, plain := i, true
		for ; i < len(b) && b[i] != quote; i++ {
			if classes[b[i]]&textPlain == 0 {
				plain = false
			}
		}
		if i == len(b) {
			return 0
		}
		a.value = b[at:i]
		if bytes.IndexByte(a.value, '>') >= 0 { // after the rows plainTags sees to it
			switch string(name) {
			case "row", "c", "f", "sheetPr":
				s.respelled = true
			}
		}
		if !plain {
			v, ok := plainText(nil, a.value)
			if !ok {
				return -1
			}
			a.value = v
		}
		s.attrs = append(s.attrs, a)
		i++
	}
}

// word reads a name into s.name, without its prefix: its whole length, 0
// when it may go on past b.
func (s *scanner) word(b []byte) int {
	from := 0
	for i := 0; i < len(b); i++ {
		k := classes[b[i]]
		switch {
		case i == from:
			if k&nameFirst == 0 {
				return -1
			}
		case k&nameLetter != 0:
		case b[i] == ':' && from == 0:
			from = i + 1
		case b[i] == ':' || b[i] >= utf8.RuneSelf:
			return -1
		default:
			s.name = b[from:i]
			return i
		}
	}
	return 0
}

func blanks(b []byte, i int) int {
	for i < len(b) && classes[b[i]]&blank != 0 {
		i++
	}
	return i
}

// instruction passes over the declaration a part starts with, where it says
// what most say; encoding/xml takes no other encoding.
func (s *scanner) instruction(b []byte) int {
	n := bytes.Index(b, []byte("?>"))
	if n < 0 {
		if len(b) > 200 {
			return -1
		}
		return 0
	}
	if n < 2 { // <?>
		return -1
	}
	switch string(bytes.ReplaceAll(b[2:n], []byte("'"), []byte(`"`))) {
	case `xml version="1.0" encoding="UTF-8" standalone="yes"`,
		`xml version="1.0" encoding="utf-8" standalone="yes"`,
		`xml version="1.0" encoding="UTF-8" standalone="no"`,
		`xml version="1.0" encoding="UTF-8"`,
		`xml version="1.0" encoding="utf-8"`,
		`xml version="1.0"`:
		s.kind = noToken
		return n + 2
	}
	return -1
}

var entities = map[string]byte{"lt": '<', "gt": '>', "amp": '&', "apos": '\'', "quot": '"'}

// plainText appends text to dst as it reads: entities replaced, line ends as
// \n. ok is false where it holds something encoding/xml has to judge.
func plainText(dst, text []byte) (out []byte, ok bool) {
	for i := 0; i < len(text); {
		c := text[i]
		switch {
		case classes[c]&textPlain != 0:
			dst = append(dst, c)
			i++
		case c == '\r':
			dst = append(dst, '\n')
			if i++; i < len(text) && text[i] == '\n' {
				i++
			}
		case c == ']':
			if bytes.HasPrefix(text[i:], []byte("]]>")) {
				return dst, false
			}
			dst = append(dst, c)
			i++
		case c == '&':
			n := bytes.IndexByte(text[i:min(len(text), i+12)], ';')
			if n < 0 {
				return dst, false
			}
			name := text[i+1 : i+n]
			if e, known := entities[string(name)]; known {
				dst = append(dst, e)
			} else {
				if len(name) < 2 || name[0] != '#' {
					return dst, false
				}
				digits, base := name[1:], 10
				if digits[0] == 'x' {
					digits, base = digits[1:], 16
				}
				v, err := strconv.ParseUint(string(digits), base, 32)
				if err != nil || !inXML(rune(v)) || v > utf8.MaxRune {
					return dst, false
				}
				dst = utf8.AppendRune(dst, rune(v))
			}
			i += n + 1
		case c >= utf8.RuneSelf:
			r, n := utf8.DecodeRune(text[i:])
			if r == utf8.RuneError && n == 1 || !inXML(r) {
				return dst, false
			}
			dst = append(dst, text[i:i+n]...)
			i += n
		default: // a control character, or a <
			return dst, false
		}
	}
	return dst, true
}

// inXML tells the characters XML may hold.
func inXML(r rune) bool {
	return r == '\t' || r == '\n' || r == '\r' || r >= 0x20 && r <= 0xD7FF || r >= 0xE000 && r <= 0xFFFD || r >= 0x10000 && r <= 0x10FFFF
}

// decode is next with encoding/xml.
func (s *scanner) decode() error {
	for {
		tok, err := s.dec.RawToken()
		if err != nil {
			return err
		}
		s.tok = tok
		switch t := tok.(type) {
		case xml.StartElement:
			s.kind, s.name, s.attrs = startToken, []byte(t.Name.Local), s.attrs[:0]
			s.qualified = s.name
			if t.Name.Space != "" {
				s.qualified = []byte(t.Name.Space + ":" + t.Name.Local)
			}
			for _, a := range t.Attr {
				s.attrs = append(s.attrs, scanAttr{prefixed: a.Name.Space != "", name: []byte(a.Name.Local), value: []byte(a.Value)})
			}
		case xml.EndElement:
			s.kind, s.name = endToken, []byte(t.Name.Local)
			s.qualified = s.name
			if t.Name.Space != "" {
				s.qualified = []byte(t.Name.Space + ":" + t.Name.Local)
			}
		case xml.CharData:
			s.kind, s.text = textToken, t
		default:
			continue
		}
		return nil
	}
}
