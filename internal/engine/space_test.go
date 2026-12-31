package engine

import (
	"runtime"
	"strings"
	"testing"
)

// A column and a row fit separately, but not their product. No clock or
// work limit should be needed to keep their allocation small.
func TestFormulaSpace(t *testing.T) {
	b := newBook(map[string]any{"Data!A1": 1})
	b.arrays["Sheet1!A1"] = Area{1, 1, 1, 1}
	e := New(b)
	for _, f := range []string{
		"SUMPRODUCT((Data!A1:A20000=TRANSPOSE(Data!A1:A20000))*1)",
		"IFERROR(SUM(POWER(SEQUENCE(3000),SEQUENCE(1,3000))),0)",
		"SUM(MMULT(SEQUENCE(3000),SEQUENCE(1,3000)))",
		"SUM(HSTACK(SEQUENCE(3000),SEQUENCE(1,3000)))",
		"SUM(TRANSPOSE(Data!A1:Z1000000))",
		"SUM(IF(SEQUENCE(3000),SEQUENCE(1,3000),0))",
		"SUM(SORT(SEQUENCE(3000),SEQUENCE(3000,1,1,0)))",
		`ROWS(TEXTSPLIT(REPT(",",3000)&REPT(";",3000),",",";"))`,
	} {
		t.Run(f, func(t *testing.T) {
			var before, after runtime.MemStats
			runtime.ReadMemStats(&before)
			v := e.Eval("Sheet1", 1, 1, f)
			runtime.ReadMemStats(&after)
			made := after.TotalAlloc - before.TotalAlloc
			if !unknownValue(v) || v.Why() != spaceWhy || made > 32<<20 || e.Late() {
				t.Errorf("%s, made %d bytes, late %v", show(v), made, e.Late())
			}
			if got := show(e.Eval("Sheet1", 1, 1, "SUMPRODUCT((SEQUENCE(4)=SEQUENCE(1,4))*1)")); got != "4" {
				t.Errorf("same engine, small product: %s", got)
			}
		})
	}
}

func TestFormulaSpaceAcrossCalls(t *testing.T) {
	// Use the last few slots to exercise the boundary without allocating
	// millions of values. A new formula read in the middle gets its own.
	e := New(newBook(map[string]any{"A1": "=SUM(SEQUENCE(9))"}))
	e.space.values = formulaValues - 4
	c := &ctx{e: e}
	c.newArr(1, 2)
	if v := c.cell("Sheet1", 1, 1); show(v) != "45" {
		t.Fatal(show(v))
	}
	c.newArr(2, 1)
	defer func() {
		if _, ok := recover().(outOfSpace); !ok {
			t.Error("separate small allocations escaped their shared budget")
		}
	}()
	c.newArr(1, 1)
}

func TestRaggedArrayBeforeAllocation(t *testing.T) {
	f := "{" + strings.Repeat("1,", 1800) + "1" + strings.Repeat(";2", 1800) + "}"
	var before, after runtime.MemStats
	runtime.ReadMemStats(&before)
	_, err := Parse(f)
	runtime.ReadMemStats(&after)
	if err == nil || after.TotalAlloc-before.TotalAlloc > 16<<20 {
		t.Fatalf("ragged array: %v; allocated %d bytes", err, after.TotalAlloc-before.TotalAlloc)
	}
}

func TestFormulaSpaceForText(t *testing.T) {
	// A few bytes left, even though there is room for many Value slots.
	c := &ctx{e: New(newBook(nil))}
	c.e.space.text = formulaText - 5
	c.binary("&", str("ab"), str("c"))
	defer func() {
		if _, ok := recover().(outOfSpace); !ok {
			t.Error("text escaped its budget")
		}
	}()
	c.binary("&", str("ab"), str("c"))
}
