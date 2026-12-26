package xlsx

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"hash/crc32"
	"io"
	"runtime"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/fault"
)

// The commands of one run hand the workbook to one another in memory, and
// deflating a large sheet, only for the next command to inflate it, takes as
// long as many a command. So there a file is written loose: a zip as any other,
// which all that reads one can read, with the parts just written stored as they
// are. Each notes how it is to be deflated, so that the file, put together when
// somebody asks for it (tight), is to the byte the one written at once.

// looseMost is how large a workbook's parts may be together for its file to be
// written loose: the memory it takes is the program's.
const looseMost = 32 << 20

// looseMark begins the comment of a part that is to be deflated; the level
// follows. No file sheets leaves has it.
const looseMark = "sheets:deflate:"

// Levels a part is deflated at: those the two editors write with.
const (
	levelFull   = 5
	levelStream = flate.BestSpeed
)

// createRaw begins a part that is packed already. Such a header goes into the file as it
// is, and says which version of unpacking the part needs: a zip writer fills that in only
// for what it packs itself. Desktop Excel opens no workbook with a part that needs less
// than 1.0 (seen on 16.118): one without a version, or from a file with such parts, gets 2.0.
func createRaw(zw *zip.Writer, fh *zip.FileHeader) (io.Writer, error) {
	if versionless(fh) {
		fh.ReaderVersion = 20
	}
	if fh.CreatorVersion == 0 {
		fh.CreatorVersion = 20
	}
	return zw.CreateRaw(fh)
}

// versionless tells whether a part says of itself what desktop Excel opens no file with.
func versionless(fh *zip.FileHeader) bool { return fh.ReaderVersion&0xff < 10 }

// looseHeader is a header for a part stored for now.
func looseHeader(name string, level int) *zip.FileHeader {
	return &zip.FileHeader{Name: name, Method: zip.Store, Comment: looseMark + strconv.Itoa(level)}
}

// looseLevel is the level a part is to be deflated at; 0 for one that is as it
// is to be.
func looseLevel(zf *zip.File) int {
	s, ok := strings.CutPrefix(zf.Comment, looseMark)
	if !ok || zf.Method != zip.Store {
		return 0
	}
	n, _ := strconv.Atoi(s)
	return n
}

// isLoose tells whether a file was written loose, or has parts copied from one.
func isLoose(data []byte) bool {
	if !bytes.Contains(data[max(0, len(data)-1<<20):], []byte(looseMark)) {
		return false
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	return err == nil && slices.ContainsFunc(zr.File, func(zf *zip.File) bool { return looseLevel(zf) != 0 })
}

// looseParts are the parts of a loose file that stand in it as they are, by
// their CRC (see guard).
func looseParts(data []byte) map[uint32][]byte {
	out := map[uint32][]byte{}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil
	}
	for _, zf := range zr.File {
		if looseLevel(zf) != 0 {
			if b := storedPart(data, zf); b != nil {
				out[zf.CRC32] = b
			}
		}
	}
	return out
}

// storedPart is the content of a part stored in data.
func storedPart(data []byte, zf *zip.File) []byte {
	at, err := zf.DataOffset()
	if err != nil || uint64(at)+zf.UncompressedSize64 > uint64(len(data)) {
		return nil
	}
	return data[at : uint64(at)+zf.UncompressedSize64 : uint64(at)+zf.UncompressedSize64]
}

// tight is a loose file put together, each part deflated as it noted.
func tight(data []byte) ([]byte, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	packed := make([][]byte, len(zr.File))
	var wg fault.Group
	turn := make(chan struct{}, runtime.GOMAXPROCS(0))
	for i, zf := range zr.File {
		level := looseLevel(zf)
		if level == 0 {
			continue
		}
		wg.Go("packing a loose part", func() {
			turn <- struct{}{}
			defer func() { <-turn }()
			b := storedPart(data, zf)
			if b == nil || crc32.ChecksumIEEE(b) != zf.CRC32 {
				return
			}
			packed[i] = deflate(b, level)
		})
	}
	wg.Wait()
	size := 0
	for i, zf := range zr.File {
		if packed[i] == nil {
			size += int(zf.CompressedSize64)
		}
		size += len(packed[i]) + 2*len(zf.Name) + 200
	}
	var out bytes.Buffer
	out.Grow(size)
	zw := zip.NewWriter(&out)
	for i, zf := range zr.File {
		if looseLevel(zf) == 0 {
			if err := copyRaw(zw, zf); err != nil {
				return nil, err
			}
			continue
		}
		if packed[i] == nil {
			return nil, zip.ErrFormat
		}
		fh := zf.FileHeader
		fh.Method, fh.Comment, fh.CompressedSize64 = zip.Deflate, "", uint64(len(packed[i]))
		w, err := createRaw(zw, &fh)
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(packed[i]); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// deflate is a part deflated; nil when it cannot be.
func deflate(b []byte, level int) []byte {
	buf := bytes.NewBuffer(make([]byte, 0, len(b)/4+64))
	fw, err := flate.NewWriter(buf, level)
	if err != nil {
		return nil
	}
	if _, err := fw.Write(b); err != nil || fw.Close() != nil {
		return nil
	}
	return buf.Bytes()
}
