package input

import (
	"bytes"
	"encoding/csv"
	"encoding/json"
	"fmt"
	"io"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Table reads rows of values from r. format is "tsv", "csv", "json" or
// "auto". JSON may be an array of arrays or an array of objects; objects
// produce a header row from their keys in first-seen order.
func Table(r io.Reader, format string, raw bool) (rows [][]Value, keys bool, err error) {
	data, err := io.ReadAll(r)
	if err != nil {
		return nil, false, err
	}
	recs, format, err := Records(data, format, raw)
	if err != nil {
		return nil, false, err
	}
	if format == "json" {
		return jsonTable(bytes.TrimPrefix(data, bom), raw)
	}
	if recs == nil {
		return nil, false, nil
	}
	rows = make([][]Value, len(recs))
	for i, rec := range recs {
		rows[i] = make([]Value, len(rec))
		for j, f := range rec {
			rows[i][j] = Parse(f, raw)
		}
	}
	return rows, false, nil
}

var bom = []byte("\xef\xbb\xbf") // Excel's CSV export starts with one

// Records are the rows of TSV or CSV as they are written there, before anyone takes their
// fields for values, and the format it is: that asked for, or the one found. JSON gives none.
// A blank line is a row whose first field is empty, as in Excel; those after the last row are
// none.
func Records(data []byte, format string, raw bool) ([][]string, string, error) {
	data = bytes.TrimPrefix(data, bom)
	if format == "" || format == "auto" {
		format = sniff(data)
	}
	switch format {
	case "json":
		return nil, format, nil
	case "csv":
		if !raw {
			data = quoteFormulas(data)
		}
		recs, err := commaRecords(data)
		return recs, format, err
	case "tsv":
		return tabRecords(data), format, nil
	}
	return nil, "", fmt.Errorf("unknown input format %q (use tsv, csv or json)", format)
}

// CSV writes rows so that Records gives them back from it, read as CSV. An empty row is ""
// there, which is a row at the end too.
func CSV(rows [][]string) []byte {
	var out bytes.Buffer
	w := csv.NewWriter(&out)
	for _, r := range rows {
		if len(r) > 1 {
			w.Write(r) // into memory: it cannot fail
			continue
		}
		w.Flush()
		out.WriteString(`"` + strings.ReplaceAll(strings.Join(r, ""), `"`, `""`) + "\"\n")
	}
	w.Flush()
	return out.Bytes()
}

func sniff(data []byte) string {
	t := bytes.TrimSpace(data)
	if len(t) > 0 && (t[0] == '[' || t[0] == '{') {
		return "json"
	}
	first, _, _ := bytes.Cut(t, []byte("\n"))
	if !bytes.Contains(first, []byte("\t")) && bytes.Contains(first, []byte(",")) || quotedColumn(t) {
		return "csv"
	}
	return "tsv"
}

// quotedColumn tells whether this is CSV of one column, which shows by its quotes alone: they
// stand around what needs them ("4,25"), or around every text, if not around the numbers.
func quotedColumn(t []byte) bool {
	if bytes.IndexByte(t, '"') < 0 || bytes.IndexByte(t, '\t') >= 0 {
		return false
	}
	cr := csv.NewReader(bytes.NewReader(t))
	cr.FieldsPerRecord = 1
	recs, err := cr.ReadAll()
	if err != nil {
		return false
	}
	need := false
	for _, rec := range recs {
		need = need || strings.ContainsAny(rec[0], "\",\n")
	}
	if need {
		return true
	}
	for line := range bytes.Lines(t) { // each a value of its own: none has a line end in it
		if line = bytes.TrimSpace(line); len(line) > 0 && line[0] != '"' && Parse(string(line), false).Kind == grid.Text {
			return false
		}
	}
	return true
}

// tabRecords splits on tabs and newlines. Backslashes are kept as they are (paths
// like C:\new must survive); values containing tabs or newlines need CSV or
// JSON input.
func tabRecords(data []byte) [][]string {
	text := strings.TrimRight(strings.ReplaceAll(string(data), "\r\n", "\n"), "\n")
	if text == "" {
		return nil
	}
	var rows [][]string
	for _, line := range strings.Split(text, "\n") {
		rows = append(rows, strings.Split(line, "\t"))
	}
	return rows
}

func commaRecords(data []byte) ([][]string, error) {
	cr := csv.NewReader(bytes.NewReader(data))
	cr.FieldsPerRecord = -1
	cr.LazyQuotes = true
	var recs [][]string
	for at := 0; ; at = int(cr.InputOffset()) {
		// The reader skips blank lines, which are rows; those at the end are none.
		var blank [][]string
		for n := lineEnd(data[at:]); n > 0; n = lineEnd(data[at:]) {
			blank, at = append(blank, []string{""}), at+n
		}
		rec, err := cr.Read()
		if err == io.EOF {
			return recs, nil
		}
		if err != nil {
			return nil, fmt.Errorf("parsing csv: %w", err)
		}
		recs = append(append(recs, blank...), rec)
	}
}

// lineEnd is how long the line end is that b begins with, 0 where it begins with none.
func lineEnd(b []byte) int {
	switch {
	case bytes.HasPrefix(b, []byte("\n")):
		return 1
	case bytes.HasPrefix(b, []byte("\r\n")):
		return 2
	}
	return 0
}

// quoteFormulas quotes the formulas nobody quoted, as CSV would have them: =SUM(B1,C1) and
// =A1&", "&B1 are one value each, though a comma stands in them. A formula with a parenthesis
// or a text that its line does not close is left as it is, to be refused.
func quoteFormulas(data []byte) []byte {
	if !bytes.Contains(data, []byte("=")) {
		return data
	}
	out := make([]byte, 0, len(data)+16)
	for i := 0; i < len(data); {
		// A field begins at i.
		if data[i] == '"' { // to the quote that closes it
			j := i + 1
			for j < len(data) && (data[j] != '"' || j+1 < len(data) && data[j+1] == '"') {
				if data[j] == '"' {
					j++
				}
				j++
			}
			j = min(j, len(data))
			out, i = append(out, data[i:j]...), j
		} else if n := formulaLen(data[i:]); n > 0 {
			out = append(out, '"')
			out = append(out, bytes.ReplaceAll(data[i:i+n], []byte(`"`), []byte(`""`))...)
			out, i = append(out, '"'), i+n
		}
		for i < len(data) && data[i] != ',' && data[i] != '\n' {
			out, i = append(out, data[i]), i+1
		}
		if i < len(data) {
			out, i = append(out, data[i]), i+1
		}
	}
	return out
}

// formulaLen is how much of a line that starts with a formula is that formula: up to the
// first comma, or the end of the line, with no parenthesis, brace, bracket or text open.
// It is 0 where there is no formula, where it is not closed, and where it holds neither a
// comma nor a quote, which CSV reads as it stands.
func formulaLen(b []byte) int {
	if b[0] != '=' {
		return 0
	}
	open, quoted, plain := 0, byte(0), true
	for i, c := range b {
		switch {
		case c == '\n' || c == '\r' && i+1 < len(b) && b[i+1] == '\n' || c == ',' && open <= 0 && quoted == 0:
			if plain || open > 0 || quoted != 0 {
				return 0
			}
			return i
		case quoted != 0:
			if c == quoted {
				quoted = 0
			}
			plain = plain && c != ','
		case c == '"' || c == '\'':
			quoted, plain = c, false
		case c == '(' || c == '{' || c == '[':
			open++
		case c == ')' || c == '}' || c == ']':
			open--
		case c == ',':
			plain = false
		}
	}
	if plain || open > 0 || quoted != 0 {
		return 0
	}
	return len(b)
}

func jsonTable(data []byte, raw bool) (rows [][]Value, keys bool, err error) {
	dec := json.NewDecoder(bytes.NewReader(data))
	dec.UseNumber()
	var top any
	if err := dec.Decode(&top); err != nil {
		return nil, false, fmt.Errorf("parsing json: %w", err)
	}
	if obj, ok := top.(map[string]any); ok {
		top = []any{obj}
	}
	items, ok := top.([]any)
	if !ok {
		return nil, false, fmt.Errorf("json input must be an array of arrays or of objects")
	}
	if len(items) == 0 {
		return nil, false, nil
	}
	if _, isObj := items[0].(map[string]any); isObj {
		rows, err = jsonObjects(data, items, raw)
		return rows, true, err
	}
	rows = make([][]Value, len(items))
	for i, it := range items {
		arr, ok := it.([]any)
		if !ok {
			arr = []any{it}
		}
		rows[i] = make([]Value, len(arr))
		for j, v := range arr {
			rows[i][j] = FromJSON(v, raw)
		}
	}
	return rows, false, nil
}

// jsonObjects keeps keys in the order they first appear in the document,
// which encoding/json maps do not preserve.
func jsonObjects(data []byte, items []any, raw bool) ([][]Value, error) {
	keys, err := objectKeyOrder(data)
	if err != nil {
		return nil, err
	}
	header := make([]Value, len(keys))
	for i, k := range keys {
		header[i] = Value{Kind: grid.Text, Text: k}
	}
	rows := [][]Value{header}
	for _, it := range items {
		obj, ok := it.(map[string]any)
		if !ok {
			return nil, fmt.Errorf("json array mixes objects and other values")
		}
		row := make([]Value, len(keys))
		for i, k := range keys {
			if v, ok := obj[k]; ok {
				row[i] = FromJSON(v, raw)
			}
		}
		rows = append(rows, row)
	}
	return rows, nil
}

// objectKeyOrder lists the keys of the objects in a top-level array (or a
// single object) in first-seen order.
func objectKeyOrder(data []byte) ([]string, error) {
	var elems []json.RawMessage
	if t := bytes.TrimSpace(data); len(t) > 0 && t[0] == '{' {
		elems = []json.RawMessage{t}
	} else if err := json.Unmarshal(t, &elems); err != nil {
		return nil, err
	}
	seen := map[string]bool{}
	var keys []string
	for _, e := range elems {
		dec := json.NewDecoder(bytes.NewReader(e))
		if tok, err := dec.Token(); err != nil || tok != json.Delim('{') {
			continue
		}
		for dec.More() {
			tok, err := dec.Token()
			if err != nil {
				return nil, err
			}
			k, _ := tok.(string)
			if !seen[k] {
				seen[k] = true
				keys = append(keys, k)
			}
			var skip json.RawMessage
			if err := dec.Decode(&skip); err != nil {
				return nil, err
			}
		}
	}
	return keys, nil
}
