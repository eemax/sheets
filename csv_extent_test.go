package sheets

import (
	"strings"
	"testing"
)

func TestCSVReplacedSheet(t *testing.T) {
	const before = "K,V,Note\nx,1,one\ny,2,two\nz,3,three\n"
	const after = "n,m\n7,8\n"
	write := Command{Words: []string{"write", "--clear"}, Input: after}
	script := func(how string) Command {
		return Command{Words: []string{"script"}, Input: `
			const sheet = workbook.getActiveWorksheet()
			sheet.getUsedRange().clear(` + how + `)
			sheet.getRange("A1:B2").setValues([["n", "m"], [7, 8]])`}
	}
	for _, tc := range []struct {
		before string
		cmd    Command
		want   string
	}{
		{before, write, after},
		{before, script(""), after},
		{before, script("'Contents'"), after},
		{before, Cmd("query", "SELECT 7 AS n, 8 AS m", "--into", "data"), after},
		{before, Cmd("clear", "data"), ""},
		{before, Cmd("clear", "A1:C4", "--all"), ""},
		{"\"\",\n,,\n", Cmd("clear", "data"), ""},
		{before + ",,\"\",\n\n", write, after},
		{",,\n,,\n", write, after},
		{"\ufeffsep=;\r\nK;V;Note\r\nx;1;one\r\ny;2;two", write, "\ufeffsep=;\r\nn;m\r\n7;8"},
		{"K,V,Note\n" + strings.Repeat("x,1,note\n", 20_000), write, after},
	} {
		checkCSVExtent(t, tc.before, tc.cmd, tc.want)
	}
}

func TestCSVLocalEditKeepsRecords(t *testing.T) {
	const before = "K,V\nx,1\ny,\"\"\r\nz,\"\""
	for _, tc := range []struct {
		before string
		cmd    Command
		want   string
	}{
		{before, Cmd("cols", "delete", "A"), "V\n1\n\"\"\r\n\"\""},
		{before, Cmd("clear", "A3:A4"), "K,V\nx,1\n\"\",\"\"\r\n\"\",\"\""},
		{before, Command{Words: []string{"script"}, Input: `workbook.getActiveWorksheet().getRange("A3:A4").clear()`}, "K,V\nx,1\n\"\",\"\"\r\n\"\",\"\""},
		{before, Cmd("query", "SELECT 7 AS n, 8 AS m", "--into", "data!A1"), "n,m\n7,8\ny,\"\"\r\nz,\"\""},
		{before, Cmd("rows", "delete", "3:4"), "K,V\nx,1"},
		{before, Cmd("cols", "delete", "A:B"), ""},
		{"K\nx\ny", Cmd("clear", "A3"), "K\nx\n\"\""},
	} {
		checkCSVExtent(t, tc.before, tc.cmd, tc.want)
	}
	said := checkCSVExtent(t, "K,V\nx,1\ny,\nz,", Cmd("cols", "delete", "A"), "V\n1\n\"\"\n\"\"")
	if !strings.Contains(said, "quotes") {
		t.Errorf("did not say why the empty fields needed quotes: %s", said)
	}
}

func checkCSVExtent(t *testing.T, before string, cmd Command, want string) string {
	t.Helper()
	w, err := Open("data.csv", []byte(before))
	if err != nil {
		t.Fatal(err)
	}
	did, err := w.Run(cmd)
	if err != nil {
		t.Errorf("%s: %v", cmd, err)
		return ""
	}
	if got, err := did.After.Bytes(); err != nil || string(got) != want {
		t.Errorf("%s: got %d bytes starting %.80q (%v), want %q", cmd, len(got), got, err, want)
	}
	return did.Said[0].Text
}
