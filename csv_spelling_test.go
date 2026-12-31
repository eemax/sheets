package sheets

import (
	"bytes"
	"fmt"
	"math/rand"
	"strings"
	"testing"
)

// The answer is made from the source fields, not by asking either version
// what its numbers are. Some of the spellings give exactly the same double.
func TestCSVOneFieldChanges(t *testing.T) {
	fields := []string{
		"2025-03-20T00:30:00+07:00", "2024-02-29 23:59:59.9999999",
		"00:00:00.00000001", "00:00:00.00000002", "2020-05-01T14:25:03.000",
		"0.123456789123456789%", "0.123456789123456781%", "7%", "7.0000%",
		"0.123456789123456789", "9007199254740993.0", "12345678901234567890",
		"1.00000000000000000001", "1.00000000000000000002", "-0", "+42.00", "1e-7",
		"€5.0000", "007", "a\r\nb", "a\"b", "a,b", "  true ", "", "Größe",
	}
	for seed := range 200 {
		rnd := rand.New(rand.NewSource(int64(seed)))
		k := someKind(rnd)
		lines := []csvLine{{[]string{"A", "B", "C", "D", "E"}, "\r\n"}}
		for i := range 6 {
			line := csvLine{end: []string{"\n", "\r\n"}[rnd.Intn(2)]}
			for j := range 5 {
				x := fields[rnd.Intn(len(fields))]
				if k.comma && !strings.Contains(x, ":") {
					x = k.number(x)
				}
				if j == 0 && i < 2 {
					x = k.number("7.25") // unambiguous decimal mark after any edit
				}
				line.fields = append(line.fields, k.put(x, true, rnd))
			}
			lines = append(lines, line)
		}
		before := k.bytes(lines)
		w, err := Open("data.csv", before)
		if err != nil {
			t.Fatal(err)
		}
		r, c := rnd.Intn(len(lines)), rnd.Intn(5)
		at := fmt.Sprintf("%c%d", 'A'+c, r+1)
		// A quote makes the spelling of the new text unambiguous too.
		did, err := w.Run(Cmd("set", at, `a"change`))
		if err != nil {
			t.Fatalf("seed %d %s: %v (before %q)", seed, at, err, before)
		}
		lines[r].fields[c] = `"a""change"`
		if got, err := did.After.Bytes(); err != nil || !bytes.Equal(got, k.bytes(lines)) {
			t.Fatalf("seed %d %s: got %q (%v), want %q", seed, at, got, err, k.bytes(lines))
		}
	}
}

func TestCSVPreciseNeighbours(t *testing.T) {
	const before = "When,Rate,Qty\n2025-03-20T00:30:00+07:00,0.123456789123456789%,1\n2024-02-29 23:59:59.9999999,7%,2\n00:00:00.00000001,1.000000000000000002,3\n"
	for _, cmd := range []Command{Cmd("set", "C2:C4", "8"), Cmd("copy", "D2:D4", "C2")} {
		w, err := Open("data.csv", []byte(before))
		if err != nil {
			t.Fatal(err)
		}
		did, err := w.Run(cmd)
		if err != nil {
			t.Fatalf("%s: %v", cmd, err)
		}
		value := "8"
		if strings.HasPrefix(cmd.String(), "copy") {
			value = ""
		}
		want := before
		for _, n := range []string{"1", "2", "3"} {
			want = strings.Replace(want, ","+n+"\n", ","+value+"\n", 1)
		}
		if got, err := did.After.Bytes(); err != nil || string(got) != want {
			t.Fatalf("%s: got %q (%v), want %q", cmd, got, err, want)
		}
	}
}

// The changed values make each row look like the other one. The last
// column is not part of the edit and its fields must not change places.
func TestCSVChangedRowsStayPut(t *testing.T) {
	const before = "A,B,Rate\nx,1,0.123456789123456789%\ny,2,0.123456789123456781%\n"
	const want = "A,B,Rate\ny,2,0.123456789123456789%\nx,1,0.123456789123456781%\n"
	w, err := Open("data.csv", []byte(before))
	if err != nil {
		t.Fatal(err)
	}
	did, err := w.Run(Cmd("set", "A2", "y", "B2", "2", "A3", "x", "B3", "1"))
	if err != nil {
		t.Fatal(err)
	}
	if got, err := did.After.Bytes(); err != nil || string(got) != want {
		t.Fatalf("got %q (%v), want %q", got, err, want)
	}
}

func TestCSVLastValueBesideQuotedEmpty(t *testing.T) {
	w, err := Open("data.csv", []byte("Note,Qty\n\"\",1\r\n"))
	if err != nil {
		t.Fatal(err)
	}
	did, err := w.Run(Cmd("clear", "B2"))
	if err != nil {
		t.Fatal(err)
	}
	if got, err := did.After.Bytes(); err != nil || string(got) != "Note,Qty\n\"\",\"\"\r\n" {
		t.Fatalf("got %q (%v)", got, err)
	}
}
