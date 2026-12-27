package cli

import (
	"bytes"
	"fmt"
	"go/ast"
	"go/parser"
	"go/token"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Follow the objects Goja can expose, starting with the global workbook.
// A new object must have its own classification, not just one for the
// method returning it. Visit an object only once (a range has a sheet
// which has ranges).
func checkScriptObjects(t *testing.T, listed map[reflect.Type]bool) {
	root := reflect.TypeOf(jsWorkbook{})
	seen := map[reflect.Type]bool{}
	var visit func(reflect.Type)
	visit = func(typ reflect.Type) {
		if seen[typ] {
			return
		}
		seen[typ] = true
		switch typ.Kind() {
		case reflect.Pointer, reflect.Slice, reflect.Array, reflect.Map:
			visit(typ.Elem())
		case reflect.Struct:
			if typ.PkgPath() != root.PkgPath() {
				return
			}
			ptr := reflect.PointerTo(typ)
			if !listed[ptr] {
				t.Errorf("classify the script object %s", ptr)
			}
			for i := range typ.NumField() {
				if f := typ.Field(i); f.IsExported() {
					visit(f.Type)
				}
			}
			for i := range ptr.NumMethod() {
				method := ptr.Method(i).Type
				for j := range method.NumOut() {
					visit(method.Out(j))
				}
			}
		}
	}
	visit(root)

	// Optional objects and arrays may be returned only as goja.Value.
	// Check the js types too, even without a concrete return signature.
	names := map[string]bool{}
	for typ := range listed {
		names[typ.Elem().Name()] = true
	}
	files, err := filepath.Glob("*.go")
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range files {
		if strings.HasSuffix(name, "_test.go") {
			continue
		}
		f, err := parser.ParseFile(token.NewFileSet(), name, nil, parser.SkipObjectResolution)
		if err != nil {
			t.Fatal(err)
		}
		for _, decl := range f.Decls {
			if d, ok := decl.(*ast.GenDecl); ok && d.Tok == token.TYPE {
				for _, spec := range d.Specs {
					n := spec.(*ast.TypeSpec).Name.Name
					if suffix, js := strings.CutPrefix(n, "js"); js && token.IsExported(suffix) && !names[n] {
						t.Errorf("classify the script object %s", n)
					}
				}
			}
		}
	}
}

// Goja exposes the exported methods of these objects. Exercise every way of
// asking for a value before every way of changing the workbook. A request
// for a formula's spelling or a cell's format needs no result.
func TestScriptAfterUnknown(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "test.xlsx")
	for _, args := range [][]string{
		{"set", file, "Data!A1", "Key", "Data!B1", "Amount", "Data!A2", "x", "Data!A3", "x", "Data!A4", "z", "Data!B2", "3", "Data!B3", "2", "Data!B4", "1",
			"List!A1", "Name", "List!B1", "Value", "List!A2", "a", "List!A3", "b", "List!B2", "1", "List!B3", "2", "Ask!A1", "Result", "Ask!A2", "=ROMAN(3)", "Ask!A3", "=ROMAN(4)"},
		{"table", "add", file, "List!A1:B3", "--name", "Items"},
		{"filter", file, "Items", "Value > 1"},
		{"name", file, "Data!B2", "Price"},
		{"rows", "group", file, "Data!2:3"},
	} {
		var out bytes.Buffer
		if Main(args, strings.NewReader(""), &out, &out) != 0 {
			t.Fatal(out.String())
		}
	}
	const setup = `
	const w=workbook,d=w.getWorksheet("Data"), a=w.getWorksheet("Ask"), u=a.getRange("A2"), v=u.getVisibleView(),
	r=d.getRange("B2"), src=d.getRange("A2"), dst=d.getRange("D2"), all=d.getRange("A1:B4"), rows=d.getRange("2:3"), t=w.getTable("Items"),
	f=r.getFormat(), b=f.getRangeBorder("EdgeBottom"), col=t.getColumn("Value"), af=t.getAutoFilter(), crit=col.getFilter(),
	n=w.getNamedItem("Price"), pane=d.getFreezePanes();`
	type object struct {
		obj           any
		metadata      string // geometry, names, formatting, formula text, and unsupported methods
		reads, writes []string
	}
	objects := []object{
		{&jsWorkbook{}, "GetWorksheet GetWorksheets GetActiveWorksheet GetFirstWorksheet GetLastWorksheet GetNamedItem GetNamedItems GetName",
			[]string{"w.getTables()", "w.getTable('Ask')"},
			[]string{"w.addWorksheet('Extra')", "w.addNamedItem('Cost',r)", "w.addTable(all,true)"}},
		{&jsWorksheet{}, "ToJSON GetName GetPosition GetVisibility GetRange GetRangeByIndexes GetCell GetUsedRange GetFreezePanes GetAutoFilter GetNamedItem AddChart GetCharts ShowOutlineLevels",
			[]string{"a.getTables()", "a.getTable('Ask')"},
			[]string{"d.addNamedItem('Cost',r)", "d.addTable(all,true)", "d.activate()", "d.setVisibility('Hidden')", "d.setName('New')", "d.copy()", "d.delete()"}},
		{&jsNamedItem{}, "GetName GetFormula GetRange GetScope", nil, []string{"n.delete()", "n.setFormula('=123')"}},
		{&jsFreeze{}, "", nil, []string{"pane.freezeAt(r)", "pane.freezeColumns(1)", "pane.freezeRows(1)", "pane.unfreeze()"}},
		{&jsRange{}, "ToJSON GetAddress GetAddressLocal GetWorksheet GetRowIndex GetColumnIndex GetRowCount GetColumnCount GetCellCount GetCell GetRow GetColumn GetOffsetRange GetResizedRange GetEntireRow GetEntireColumn GetLastCell GetLastRow GetLastColumn GetUsedRange GetNumberFormat GetNumberFormats GetFormat GetSort GetVisibleView GetRowHidden GetColumnHidden AddConditionalFormat GetDataValidation",
			[]string{"u.getFormula()", "u.getFormulas()", "u.getValue()", "u.getValues()", "u.getText()", "u.getTexts()", "u.getValueType()", "u.getValueTypes()", "u.find('III')", "u.getSurroundingRegion()"},
			[]string{"r.setValue(5)", "r.setValues([[5]])", "r.setFormula('=5')", "r.setFormulas([['=5']])", "r.setNumberFormat('0.00')", "r.setNumberFormats([['0.00']])", "r.setHyperlink({address:'https://example.org'})", "r.clear()", "rows.delete()", "r.getEntireColumn().delete()", "rows.insert()", "r.copyFrom(src)", "r.moveTo(dst)", "all.removeDuplicates([0],true)", "rows.group()", "rows.ungroup()", "rows.hideGroupDetails()", "rows.showGroupDetails()"}},
		{&jsRangeView{}, "GetRowCount GetColumnCount GetRange GetRows GetCellAddresses", []string{"v.getFormulas()", "v.getValues()", "v.getTexts()"}, nil},
		{&jsRemoved{}, "GetRemoved GetUniqueRemaining", nil, nil},
		{&jsFormat{}, "GetFont GetFill GetRangeBorder AutofitRows", nil, []string{"f.setHorizontalAlignment('Left')", "f.setVerticalAlignment('Top')", "f.setWrapText(true)", "f.setIndentLevel(1)", "f.setTextOrientation(20)", "f.setColumnWidth(80)", "f.setRowHeight(30)", "f.autofitColumns()"}},
		{&jsFont{}, "", nil, []string{"f.getFont().setBold(true)", "f.getFont().setItalic(true)", "f.getFont().setName('Arial')", "f.getFont().setSize(14)", "f.getFont().setStrikethrough(true)", "f.getFont().setUnderline('Single')", "f.getFont().setColor('#ff0000')"}},
		{&jsFill{}, "", nil, []string{"f.getFill().setColor('#ff0000')", "f.getFill().clear()"}},
		{&jsBorder{}, "GetStyle GetWeight GetColor", nil, []string{"b.setStyle('Double')", "b.setWeight('Medium')", "b.setColor('#ff0000')"}},
		{&jsSort{}, "", nil, []string{"all.getSort().apply([{key:1}],false,true)"}},
		{&jsTable{}, "ToJSON GetName GetWorksheet GetRange GetHeaderRowRange GetRangeBetweenHeaderAndTotal GetTotalRowRange GetShowTotals GetRowCount GetColumns GetColumnByName GetColumn GetSort GetAutoFilter GetPredefinedTableStyle SetShowHeaders Delete", nil,
			[]string{"t.addRow(-1,['c',4])", "t.addRows(-1,[['c',4]])", "t.deleteRowsAt(0,1)", "t.addColumn(-1,[],'Other')", "t.clearFilters()", "t.reapplyFilters()", "t.setName('Stock')", "t.resize('List!A1:B4')", "t.convertToRange()", "t.setPredefinedTableStyle('TableStyleMedium2')", "t.setShowTotals(true)"}},
		{&jsTableColumn{}, "ToJSON GetName GetIndex GetRange GetHeaderRowRange GetRangeBetweenHeaderAndTotal GetTotalRowRange GetFilter", nil, []string{"col.delete()"}},
		{&jsAutoFilter{}, "GetEnabled GetIsDataFiltered GetRange", nil, []string{"d.getAutoFilter().apply(all)", "af.clearCriteria()", "af.clearColumnCriteria(1)", "af.remove()", "af.reapply()"}},
		{&jsFilter{}, "", nil, []string{"crit.clear()", "crit.apply({filterOn:'Values',values:['2']})", "crit.applyValuesFilter(['1'])", "crit.applyCustomFilter('>1')", "crit.applyTopItemsFilter(1)", "crit.applyBottomItemsFilter(1)", "crit.applyTopPercentFilter(50)", "crit.applyBottomPercentFilter(50)", "crit.applyDynamicFilter('AboveAverage')"}},
	}
	var reads, writes []string
	classified := map[reflect.Type]bool{}
	for _, o := range objects {
		typ := reflect.TypeOf(o.obj)
		classified[typ] = true
		listed := " " + o.metadata + " "
		for _, call := range append(o.reads, o.writes...) {
			name, _, _ := strings.Cut(call[strings.LastIndex(call[:strings.LastIndex(call, "(")], ".")+1:], "(")
			listed += strings.ToUpper(name[:1]) + name[1:] + " "
		}
		for i := 0; i < typ.NumMethod(); i++ {
			if !strings.Contains(listed, " "+typ.Method(i).Name+" ") {
				t.Errorf("classify %s.%s", typ, typ.Method(i).Name)
			}
		}
		reads = append(reads, o.reads...)
		writes = append(writes, o.writes...)
	}
	checkScriptObjects(t, classified)
	for _, read := range append([]string{""}, reads...) {
		for _, write := range writes {
			func() {
				b, err := xlsx.StartBatch(file)
				if err != nil {
					t.Fatal(err)
				}
				defer b.End()
				a := &app{}
				a.begins(file, b)
				s := newScriptSession(a, file)
				defer s.close()
				if strings.Contains(read, ".getFormula") {
					// For a constant these getters return its value. Simulate
					// a broken shared string on the private sheet being read.
					s.state().Sheet("Ask").Set(2, 1, grid.Cell{Pending: true, Computed: true})
				}
				_, err = s.run("test", fmt.Sprintf("%s %s; %s", setup, read, write), nil, 0)
				if err != nil || s.dependent != (read != "") || s.unknown["Ask!A2"] != (read != "") {
					t.Fatalf("%s then %s: %v, dependent %v, read %v", read, write, err, s.dependent, s.unknown)
				}
			}()
		}
	}
}
