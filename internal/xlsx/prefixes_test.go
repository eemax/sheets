package xlsx

import "testing"

func TestStartOf(t *testing.T) {
	if got := string(startOf([]byte(`<?xml version="1.0"?><!-- <a> --><b c=">"><d/>`))); got != `<b c=">">` {
		t.Error(got)
	}
}

func TestUsualPrefixes(t *testing.T) {
	const (
		x14  = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
		xm   = "http://schemas.microsoft.com/office/excel/2006/main"
		both = ` xmlns:x14="` + x14 + `" xmlns:xm="` + xm + `"`
	)
	for _, c := range []struct{ name, root, in, want string }{
		{"as Excel writes", "", `<ext xmlns:x14="` + x14 + `"><x14:a><xm:f xmlns:xm="` + xm + `">A</xm:f></x14:a></ext></worksheet>`, ""},
		{"another prefix", "", `<ext xmlns:p="` + x14 + `" xmlns:q='` + xm + `'><p:a p:z="1"><q:f>A &lt; B</q:f><p:b/></p:a><c/></ext></worksheet>`,
			`<ext` + both + ` xmlns:p="` + x14 + `" xmlns:q='` + xm + `'><x14:a p:z="1"><xm:f>A &lt; B</xm:f><x14:b/></x14:a><c/></ext></worksheet>`},
		{"none", "", `<ext><a xmlns="` + x14 + `"><b/></a></ext><c/></worksheet>`, `<ext` + both + `><x14:a xmlns="` + x14 + `"><x14:b/></x14:a></ext><c/></worksheet>`},
		{"declared by the sheet", `<worksheet xmlns="m" xmlns:p="` + x14 + `">`, `<ext><p:a>x</p:a><p:a/></ext></worksheet>`,
			`<ext` + both + `><x14:a>x</x14:a><x14:a/></ext></worksheet>`},
		{"one prefix for two things", "", `<ext xmlns:x14="u" xmlns:xm="` + xm + `"><x14:a xmlns:p="` + x14 + `"><p:b/></x14:a></ext>`,
			`<ext xmlns:x14="u" xmlns:xm="` + xm + `"><x14:a xmlns:p="` + x14 + `"><x14:b xmlns:x14="` + x14 + `"/></x14:a></ext>`},
		{"a bare > in a value", "", `<a b="A > B" c='x> "'/><ext xmlns:p="` + x14 + `"><p:a b="1 > 0">x</p:a ></ext></worksheet>`,
			`<a b="A &gt; B" c='x&gt; "'/><ext` + both + ` xmlns:p="` + x14 + `"><x14:a b="1 &gt; 0">x</x14:a></ext></worksheet>`},
		{"tags that are none", "", `<!-- <old> note --><ext xmlns:p="` + x14 + `"><p:a><![CDATA[<p:b>]]></p:a><!-- </p:a> --><?x <y> ?></ext></worksheet>`,
			`<!-- <old> note --><ext` + both + ` xmlns:p="` + x14 + `"><x14:a><![CDATA[<p:b>]]></x14:a><!-- </p:a> --><?x <y> ?></ext></worksheet>`},
		{"not closed in turn", "", `<ext xmlns:p="` + x14 + `"><p:a><b></p:a></b></ext>`, ""},
		{"not closed", "", `<ext xmlns:p="` + x14 + `"><p:a></ext>`, ""},
	} {
		if c.want == "" {
			c.want = c.in
		}
		if got := string(usualPrefixes([]byte(c.root), []byte(c.in))); got != c.want {
			t.Errorf("%s:\n got %s\nwant %s", c.name, got, c.want)
		}
	}
}

func TestPlainTags(t *testing.T) {
	for in, want := range map[string]string{
		`<a b="c">x > y</a>`:            ``,
		`<a b="c > d" e='">'/><f/>`:     `<a b="c &gt; d" e='"&gt;'/><f/>`,
		`<!-- "> --><a b=">"/>`:         `<!-- "> --><a b="&gt;"/>`,
		`<![CDATA[<a b=">"]]><a b=""/>`: ``,
		`<?x ">" ?><a/> "it's > that"`:  ``,
		`<a b=">`:                       ``,
		`<a b=">"/><!-- `:               ``,
		`<a b="<c d=">"/>`:              ``,
	} {
		if want == "" {
			want = in
		}
		if got := string(plainTags([]byte(in))); got != want {
			t.Errorf("%s: %s, want %s", in, got, want)
		}
	}
}
