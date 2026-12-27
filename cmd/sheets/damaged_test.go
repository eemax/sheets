package main

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"hash/crc32"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"syscall"
	"testing"
	"time"
)

// What sheets does with files that are cut off, lie about their size or hold
// far more than a sheet should: a plain message or a right answer, in little
// time and memory, and never a file half written.

const (
	xmlHead = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
	oxml    = "http://schemas.openxmlformats.org/"
	wsHead  = xmlHead + `<worksheet xmlns="` + oxml + `spreadsheetml/2006/main">`
)

// workbookOf is a workbook with one sheet, Data: its XML, or with raw the
// part as it lies in the file.
func workbookOf(t *testing.T, sheet string, raw *zip.FileHeader, packed []byte) []byte {
	t.Helper()
	var out bytes.Buffer
	z := zip.NewWriter(&out)
	add := func(name, text string) {
		w, err := z.Create(name)
		if err == nil {
			_, err = w.Write([]byte(text))
		}
		if err != nil {
			t.Fatal(err)
		}
	}
	add("[Content_Types].xml", xmlHead+`<Types xmlns="`+oxml+`package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`)
	add("_rels/.rels", xmlHead+`<Relationships xmlns="`+oxml+`package/2006/relationships"><Relationship Id="rId1" Type="`+oxml+`officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
	add("xl/workbook.xml", xmlHead+`<workbook xmlns="`+oxml+`spreadsheetml/2006/main" xmlns:r="`+oxml+`officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`)
	add("xl/_rels/workbook.xml.rels", xmlHead+`<Relationships xmlns="`+oxml+`package/2006/relationships"><Relationship Id="rId1" Type="`+oxml+`officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`)
	if raw == nil {
		add("xl/worksheets/sheet1.xml", sheet)
	} else {
		w, err := z.CreateRaw(raw)
		if err == nil {
			_, err = w.Write(packed)
		}
		if err != nil {
			t.Fatal(err)
		}
	}
	if err := z.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// swollen is a sheet of start, a megabyte of fill mb times over, and end; the
// file says it is says long, or the truth for 0.
func swollen(t *testing.T, start string, fill byte, mb int, end string, says uint64) []byte {
	t.Helper()
	var packed bytes.Buffer
	piece := func(b []byte, last bool) []byte {
		packed.Reset()
		w, _ := flate.NewWriter(&packed, flate.BestSpeed)
		w.Write(b)
		if last {
			w.Close()
		} else {
			w.Flush()
		}
		return bytes.Clone(packed.Bytes())
	}
	block := bytes.Repeat([]byte{fill}, 1<<20)
	first, middle, last := piece([]byte(start), false), piece(block, false), piece([]byte(end), true)
	sum := crc32.NewIEEE()
	sum.Write([]byte(start))
	all := first
	for range mb {
		all = append(all, middle...)
		sum.Write(block)
	}
	sum.Write([]byte(end))
	size := uint64(len(start) + mb<<20 + len(end))
	if says == 0 {
		says = size
	}
	all = append(all, last...)
	return workbookOf(t, "", &zip.FileHeader{Name: "xl/worksheets/sheet1.xml", Method: zip.Deflate, CRC32: sum.Sum32(), CompressedSize64: uint64(len(all)), UncompressedSize64: says}, all)
}

type outcome struct {
	out  string
	ok   bool
	mb   int
	time time.Duration
}

// sheetsRun runs a command as a process of its own, two minutes at most.
func sheetsRun(t *testing.T, dir string, args ...string) outcome {
	t.Helper()
	cmd := exec.Command("sheets", args...)
	cmd.Dir = dir
	cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(dir, "cache"))
	var out bytes.Buffer
	cmd.Stdout, cmd.Stderr = &out, &out
	start := time.Now()
	stop := time.AfterFunc(2*time.Minute*raceMore, func() { cmd.Process.Kill() })
	defer stop.Stop()
	err := cmd.Run()
	o := outcome{out: out.String(), ok: err == nil, time: time.Since(start)}
	if u, ok := cmd.ProcessState.SysUsage().(*syscall.Rusage); ok {
		o.mb = int(u.Maxrss >> 10)
		if runtime.GOOS == "darwin" {
			o.mb >>= 10
		}
	}
	return o
}

func TestDamagedFiles(t *testing.T) {
	rows := `<row r="1"><c r="A1" t="str"><v>Units</v></c><c r="B1" t="str"><v>Price</v></c></row>`
	for _, r := range []string{"2", "3", "4", "5", "6", "7", "8", "9", "10"} {
		rows += `<row r="` + r + `"><c r="A` + r + `"><v>` + r + `</v></c><c r="B` + r + `"><v>5</v></c></row>`
	}
	good := workbookOf(t, wsHead+`<dimension ref="A1:XFD1048576"/><sheetData>`+rows+`</sheetData></worksheet>`, nil, nil)
	long := "a,b\n1," + strings.Repeat("x", 50<<20) + "\n"
	files := []struct {
		name string
		data []byte
		// says is in the message of every command, "" where all must work.
		says string
		mb   int
	}{
		{"claims.xlsx", good, "", 120},
		{"far.xlsx", workbookOf(t, wsHead+`<sheetData>`+rows+`<row r="1048576"><c r="XFD1048576"><v>5</v></c></row></sheetData></worksheet>`, nil, nil), "", 700},
		{"past.xlsx", workbookOf(t, wsHead+`<sheetData><row r="2000000000"><c><v>5</v></c></row></sheetData></worksheet>`, nil, nil), "the file is damaged", 120},
		{"cut.xlsx", good[:len(good)/2], "not an xlsx file", 120},
		{"bomb.xlsx", swollen(t, wsHead+`<sheetData>`, ' ', 3000, `</sheetData></worksheet>`, 0), "made to fill memory", 120},
		{"text.xlsx", swollen(t, wsHead+`<sheetData><row r="1"><c r="A1" t="str"><v>`, 'a', 600, `</v></c></row></sheetData></worksheet>`, 0), "one text of more than 64 MB", 400},
		{"lies.xlsx", swollen(t, wsHead+`<sheetData>`+rows+`</sheetData>`, ' ', 600, `</worksheet>`, 2000), "holds more than the file says", 200},
		{"line.csv", []byte(long), "", 900},
		{"columns.csv", []byte("a,b\n" + strings.Repeat("1,", 25<<20) + "\n"), "columns, and a sheet holds", 300},
		{"quote.csv", []byte("a,b\n1,\"" + strings.Repeat("x\n", 25<<20)), "", 1000},
	}
	for _, f := range files {
		t.Run(f.name, func(t *testing.T) {
			t.Parallel()
			dir := t.TempDir()
			at := filepath.Join(dir, f.name)
			if err := os.WriteFile(at, f.data, 0o644); err != nil {
				t.Fatal(err)
			}
			for _, args := range [][]string{{"info", f.name}, {"read", f.name, "A1:B3"}, {"render", f.name, "A1:B3", "-o", "o.png"}, {"set", f.name, "A3", "7"}} {
				if args[0] == "render" && strings.HasSuffix(f.name, ".csv") {
					continue
				}
				o := sheetsRun(t, dir, args...)
				t.Logf("%s: %v, %d MB: %.200s", args[0], o.time.Round(time.Millisecond), o.mb, o.out)
				if strings.Contains(o.out, "goroutine ") || strings.Contains(o.out, "panic") {
					t.Fatalf("%s crashed:\n%.3000s", args[0], o.out)
				}
				says := f.says
				if f.name == "quote.csv" && args[0] == "set" {
					says = "never closed" // read, and said; an edit would keep the little that is read
				}
				if o.ok != (says == "") || !strings.Contains(o.out, says) {
					t.Errorf("%s: worked %v, want %q:\n%.600s", args[0], o.ok, says, o.out)
				}
				if o.mb > f.mb*raceMore {
					t.Errorf("%s took %d MB, more than %d", args[0], o.mb, f.mb*raceMore)
				}
			}
			if now, err := os.ReadFile(at); f.says != "" && (err != nil || !bytes.Equal(now, f.data)) {
				t.Errorf("the file changed, or is gone: %v", err)
			}
		})
	}
}

// A save that cannot be finished, for want of room or because it is stopped,
// leaves the file as it was, or as it was to be, and nothing half written in
// its place.
func TestSaveCutShort(t *testing.T) {
	dir := t.TempDir()
	var rows, csv strings.Builder
	for r := 1; r <= 20000; r++ {
		n := strconv.Itoa(r)
		rows.WriteString(`<row r="` + n + `"><c r="A` + n + `"><v>` + n + `</v></c><c r="B` + n + `"><v>` + strconv.Itoa(r*7919%10007) + `</v></c></row>`)
		csv.WriteString(n + "," + strconv.Itoa(r*7919%10007) + "\n")
	}
	files := map[string][]byte{
		"book.xlsx": workbookOf(t, wsHead+`<sheetData>`+rows.String()+`</sheetData></worksheet>`, nil, nil),
		"list.csv":  []byte(csv.String()),
	}
	for name, before := range files {
		at := filepath.Join(dir, name)
		put := func() {
			t.Helper()
			if err := os.WriteFile(at, before, 0o644); err != nil {
				t.Fatal(err)
			}
		}
		put()
		took := sheetsRun(t, dir, "set", name, "A3", "7")
		after, _ := os.ReadFile(at)
		if !took.ok || bytes.Equal(after, before) {
			t.Fatalf("%s: %s", name, took.out)
		}

		// A limit on the size of a file stands for a full disk: the write
		// fails partway in the same place.
		put()
		cmd := exec.Command("sh", "-c", `ulimit -f 32; exec sheets set "$0" A3 7`, name)
		cmd.Dir = dir
		cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(dir, "none"))
		out, err := cmd.CombinedOutput()
		t.Logf("%s, no room: %s", name, out)
		if now, _ := os.ReadFile(at); err == nil || !bytes.Equal(now, before) || !strings.Contains(string(out), "cannot write "+name) {
			t.Errorf("%s, no room: %v, file as it was %v: %s", name, err, bytes.Equal(now, before), out)
		}

		// Killed, at moments spread over the time it takes.
		was, is := 0, 0
		for i := range 24 {
			put()
			cmd := exec.Command("sheets", "set", name, "A3", "7")
			cmd.Dir = dir
			cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(dir, "cache"))
			if err := cmd.Start(); err != nil {
				t.Fatal(err)
			}
			time.Sleep(took.time * time.Duration(i) / 16)
			cmd.Process.Kill()
			cmd.Wait()
			switch now, err := os.ReadFile(at); {
			case bytes.Equal(now, before):
				was++
			case bytes.Equal(now, after):
				is++
			default:
				t.Fatalf("%s, stopped: neither the old file nor the new one: %d bytes, %v", name, len(now), err)
			}
		}
		t.Logf("%s, stopped: %d times the old file, %d the new one", name, was, is)
	}
}
