package undo

import (
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

// A damaged last record is not an invitation to undo an earlier change,
// nor is a missing flag evidence that a file should be removed.
func TestUndoNeedsProof(t *testing.T) {
	_, files := own(t)
	path := filepath.Join(files, "book.csv")
	dir := file(t, path, 0, 3, time.Hour, time.Minute)
	meta := filepath.Join(dir, name(2, ".json"))
	entries, err := List(path)
	if err != nil || len(entries) != 2 {
		t.Fatalf("entries: %v, %v", entries, err)
	}
	for _, problem := range []string{"truncated", "sequence", "path", "creation", "no checksum"} {
		t.Run(problem, func(t *testing.T) {
			e := entries[1]
			switch problem {
			case "sequence":
				e.Seq++
			case "path":
				e.Path += ".other"
			case "creation":
				e.Existed = false
			case "no checksum":
				e.Before = ""
			}
			data, err := json.Marshal(e)
			if err != nil {
				t.Fatal(err)
			}
			if problem == "truncated" {
				data = data[:len(data)/2]
			}
			write(t, meta, string(data), time.Now())
			if _, _, err := Undo(path, true); err == nil || !strings.Contains(err.Error(), "cannot verify") {
				t.Fatalf("undo: %v", err)
			}
			if got, err := os.ReadFile(path); err != nil || string(got) != "now" {
				t.Fatalf("file holds %q: %v", got, err)
			}
			want(t, dir, "1.json 1.xlsx 2.json 2.xlsx")
		})
	}
}

// Even a matching checksum further back, or one for a different file,
// cannot stand in for a missing link. Nor can it override an explicit
// checksum or prove that there was no file before an old change.
func TestUndoOldJournalNeedsProof(t *testing.T) {
	_, files := own(t)
	path := filepath.Join(files, "book.csv")
	dir := file(t, path, 0, 3, time.Hour, time.Minute, 0)
	_, real, err := dirFor(path)
	if err != nil {
		t.Fatal(err)
	}
	record := func(seq int, file, extra string, existed bool) string {
		return fmt.Sprintf(`{"seq":%d,"path":%q,"after":"%s","existed":%t%s}`, seq, file, digest([]byte("xxx")), existed, extra)
	}
	write(t, filepath.Join(dir, name(1, ".json")), record(1, real, "", true), time.Now())
	for _, problem := range []string{"wrong path", "broken link", "creation", "empty", "null", "mismatch"} {
		t.Run(problem, func(t *testing.T) {
			prev, extra := record(2, real, "", true), ""
			switch problem {
			case "wrong path":
				prev = record(2, real+".other", "", true)
			case "broken link":
				prev = "{"
			case "empty":
				extra = `,"before":""`
			case "null":
				extra = `,"before":null`
			case "mismatch":
				extra = `,"before":"` + digest([]byte("yyy")) + `"`
			}
			write(t, filepath.Join(dir, name(2, ".json")), prev, time.Now())
			write(t, filepath.Join(dir, name(3, ".json")), record(3, real, extra, problem != "creation"), time.Now())
			if _, _, err := Undo(path, true); err == nil {
				t.Fatal("undid an unverified change")
			}
			if got, err := os.ReadFile(path); err != nil || string(got) != "now" {
				t.Fatalf("file holds %q: %v", got, err)
			}
			want(t, dir, "1.json 1.xlsx 2.json 2.xlsx 3.json 3.xlsx")
		})
	}
}

func TestUndoForceNeedsRoomForTheOutsideVersion(t *testing.T) {
	if os.Geteuid() == 0 {
		t.Skip("can write even in a read-only folder")
	}
	_, files := own(t)
	path := filepath.Join(files, "book.csv")
	dir := file(t, path, 0, 5, time.Minute)
	write(t, path, "outside", time.Now())
	if err := os.Chmod(dir, 0500); err != nil {
		t.Fatal(err)
	}
	defer os.Chmod(dir, 0700)
	if _, _, err := Undo(path, true); err == nil || !strings.Contains(err.Error(), "cannot keep") {
		t.Fatalf("undo: %v", err)
	}
	if got, err := os.ReadFile(path); err != nil || string(got) != "outside" {
		t.Fatalf("file holds %q: %v", got, err)
	}
	want(t, dir, "1.json 1.xlsx")
}

func TestUndoEmptyIsNotAbsent(t *testing.T) {
	_, files := own(t)
	path := filepath.Join(files, "book.csv")
	write(t, path, "now", time.Now())
	if err := Record(path, []byte{}, []byte("now"), "edit"); err != nil {
		t.Fatal(err)
	}
	if _, moved, err := Undo(path, true); err != nil || moved != "" {
		t.Fatalf("undo: %s, %v", moved, err)
	}
	if got, err := os.ReadFile(path); err != nil || len(got) != 0 {
		t.Fatalf("file holds %q: %v", got, err)
	}
}

// The size limit cannot take a rescue out from under undo. Once past
// its first day the ordinary journal bounds still apply.
func TestUndoRescueHasTimeToBeRecovered(t *testing.T) {
	journal, files := own(t)
	for _, ext := range []string{".xlsx", ".xlsm", ".csv", ".tsv"} {
		path := filepath.Join(files, "book"+ext)
		dir := file(t, path, 0, 4, time.Hour)
		write(t, path, "outside", time.Now())
		_, moved, err := Undo(path, true)
		if err != nil || filepath.Ext(moved) != ext {
			t.Fatalf("%s: moved to %q, %v", path, moved, err)
		}
		want(t, dir, filepath.Base(moved))
	}
	for _, age := range []time.Duration{0, 25 * time.Hour} {
		l := after(age)
		l.bytes = 0
		tidy(journal, l)
		rescues, err := filepath.Glob(filepath.Join(journal, "*", "*.undone.*"))
		if err != nil || age == 0 && len(rescues) != 4 || age > 0 && len(rescues) != 0 {
			t.Fatalf("at %s: rescues %v, %v", age, rescues, err)
		}
	}
}
