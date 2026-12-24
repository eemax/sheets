// Command faults puts a call of fault.At at the head of every function of the folders
// given, for faults.sh, which has one of them go wrong in the middle of an edit. It is
// for a copy of the code: the files are written over.
package main

import (
	"fmt"
	"go/ast"
	"go/parser"
	"go/token"
	"log"
	"os"
	"path/filepath"
	"slices"
	"strings"
)

func main() {
	n := 0
	for _, dir := range os.Args[1:] {
		files, err := filepath.Glob(filepath.Join(dir, "*.go"))
		if err != nil {
			log.Fatal(err)
		}
		for _, p := range files {
			if strings.HasSuffix(p, "_test.go") || filepath.Base(p) == "fault.go" { // which does the catching
				continue
			}
			k, err := into(p)
			if err != nil {
				log.Fatal(err)
			}
			n += k
		}
	}
	fmt.Println(n, "functions")
}

// into gives each function of a file its call, but those of a line and init.
func into(path string) (n int, err error) {
	b, err := os.ReadFile(path)
	if err != nil {
		return 0, err
	}
	set := token.NewFileSet()
	f, err := parser.ParseFile(set, path, b, 0)
	if err != nil {
		return 0, err
	}
	s := string(b)
	for _, d := range slices.Backward(f.Decls) {
		if fn, ok := d.(*ast.FuncDecl); ok && fn.Body != nil && fn.Name.Name != "init" && len(fn.Body.List) > 1 {
			at := set.Position(fn.Body.Lbrace).Offset + 1
			if first, ok := fn.Body.List[0].(*ast.DeferStmt); ok { // which may be what catches it
				at = set.Position(first.End()).Offset
				s = s[:at] + ";" + s[at:]
				at++
			}
			s, n = s[:at]+`madefault.At("anywhere");`+s[at:], n+1
		}
	}
	if n == 0 {
		return 0, nil
	}
	at := set.Position(f.Name.End()).Offset
	s = s[:at] + "\nimport madefault \"github.com/eemax/sheets/internal/fault\"\n" + s[at:]
	return n, os.WriteFile(path, []byte(s), 0o644)
}
