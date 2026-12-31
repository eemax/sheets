package delim

// Spellings gives both forms of each field of row i (from zero) in one
// pass: the spelling in the file and the text read from it.
func (f *File) Spellings(i int, give func(raw, text string)) {
	if i < 0 || i >= len(f.rows) || f.rows[i].fields == 0 {
		return
	}
	f.in.Each(f.raw(i), func(raw, text string) bool {
		give(raw, text)
		return true
	})
}
