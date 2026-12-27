package cli

import (
	"go/ast"
	"go/parser"
	"go/token"
	"path/filepath"
	"strings"
	"testing"
)

// A command added tomorrow must go through the same output checks. Inspect
// the whole package, not just the commands known to have output files today.
func TestCommandsDoNotWriteFilesDirectly(t *testing.T) {
	files, err := filepath.Glob("*.go")
	if err != nil || len(files) == 0 {
		t.Fatal("cannot find command files", err)
	}
	for _, name := range files {
		if strings.HasSuffix(name, "_test.go") {
			continue
		}
		fset := token.NewFileSet()
		f, err := parser.ParseFile(fset, name, nil, 0)
		if err != nil {
			t.Fatal(err)
		}
		ast.Inspect(f, func(n ast.Node) bool {
			s, ok := n.(*ast.SelectorExpr)
			if !ok {
				return true
			}
			p, ok := s.X.(*ast.Ident)
			if !ok || p.Obj != nil {
				return true
			}
			switch p.Name + "." + s.Sel.Name {
			case "os.Create", "os.CreateTemp", "os.OpenFile", "os.Rename", "os.Remove", "os.RemoveAll", "os.WriteFile", "os.Truncate", "os.Link", "os.Symlink":
				t.Errorf("%s: write outputs through makeFile or makeBook", fset.Position(s.Pos()))
			case "xlsx.WriteFile", "xlsx.CreateFile", "claim.Create", "claim.Publish":
				if name != "files.go" && name != "skill.go" {
					t.Errorf("%s: keep file output in files.go", fset.Position(s.Pos()))
				}
			}
			return true
		})
	}
}
