package grid

// Pivot is a pivot table, not an Excel table. Its stored cells (including
// report filters and blanks) belong to Excel. A cache may feed several
// pivots; the definition in Part is the sheet's own.
type Pivot struct {
	Name, Part string
	Cache      string // the cache definition part
	Range      Range
	Sources    []PivotSource
	Problem    string
}

// PivotSource is one local worksheet source of a pivot cache. Ref is a
// range; Name can be a defined name or an Excel table.
type PivotSource struct {
	Sheet, Ref, Name string
	Consolidation    bool
}
