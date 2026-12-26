package xlsx

import (
	"maps"
	"reflect"
	"slices"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// setColWidths gives columns a width, each its own, as SetColWidth does for one. That takes
// the list of columns apart each time, one by one, and a sheet may have 16,384 of them.
func setColWidths(f *excelize.File, sheet string, widths map[int]float64) error {
	cols := slices.Sorted(maps.Keys(widths))
	one := func(col int) error {
		return f.SetColWidth(sheet, grid.ColName(col), grid.ColName(col), widths[col])
	}
	if len(cols) == 0 {
		return nil
	}
	// The first the usual way: it tells of what is wrong, and there is a list then.
	if err := one(cols[0]); err != nil || len(cols) == 1 {
		return err
	}
	_, ws, err := worksheetIn(f, sheet)
	if err != nil {
		return err
	}
	list := ws.FieldByName("Cols")
	if !list.IsValid() || list.Kind() != reflect.Pointer || list.IsNil() {
		return slowly(cols[1:], one)
	}
	list = list.Elem().FieldByName("Col")
	if !list.IsValid() || !list.CanSet() || list.Kind() != reflect.Slice || !hasFields(list.Type().Elem(), "Min", "Max", "Width", "CustomWidth") {
		return slowly(cols[1:], one)
	}
	out := reflect.MakeSlice(list.Type(), 0, list.Len()+len(cols))
	give := func(c reflect.Value, col int) {
		w := widths[col]
		c.FieldByName("Min").SetInt(int64(col))
		c.FieldByName("Max").SetInt(int64(col))
		c.FieldByName("Width").Set(reflect.ValueOf(&w))
		c.FieldByName("CustomWidth").SetBool(true)
	}
	given := map[int]bool{}
	for i := range list.Len() {
		was := list.Index(i)
		from, to := int(was.FieldByName("Min").Int()), int(was.FieldByName("Max").Int())
		keep := func(a, b int) {
			if a > b {
				return
			}
			out = reflect.Append(out, was)
			c := out.Index(out.Len() - 1)
			c.FieldByName("Min").SetInt(int64(a))
			c.FieldByName("Max").SetInt(int64(b))
		}
		at, _ := slices.BinarySearch(cols, from)
		for ; at < len(cols) && cols[at] <= to; at++ {
			col := cols[at]
			keep(from, col-1)
			out = reflect.Append(out, was)
			give(out.Index(out.Len()-1), col)
			given[col], from = true, col+1
		}
		keep(from, to)
	}
	for _, col := range cols {
		if widths[col] > excelize.MaxColumnWidth {
			return excelize.ErrColumnWidth
		}
		if !given[col] {
			out = reflect.Append(out, reflect.New(list.Type().Elem()).Elem())
			give(out.Index(out.Len()-1), col)
		}
	}
	list.Set(out)
	return nil
}

func slowly(cols []int, one func(int) error) error {
	for _, col := range cols {
		if err := one(col); err != nil {
			return err
		}
	}
	return nil
}

func hasFields(t reflect.Type, names ...string) bool {
	return t.Kind() == reflect.Struct && !slices.ContainsFunc(names, func(n string) bool { _, ok := t.FieldByName(n); return !ok })
}
