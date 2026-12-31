package engine

// The inputs may both fit easily while the result doesn't: comparing a
// column of n numbers with its transpose makes n*n values. Check before
// allocating, not at the next tick. Count intermediate arrays too (a LET
// can hold many at once) and the text a function or operator produces,
// besides the Value slots that point at it. This is a budget for formula
// work, not a limit on the workbook or the engine's shared indexes.
const (
	formulaValues = 1 << 22 // 224 MiB of Value slots, as many as SEQUENCE allows
	formulaText   = 128 << 20
	spaceWhy      = "its intermediate values exceed the sheets calculator's memory limit for one formula"
)

type formulaSpace struct {
	values, text int
}

type outOfSpace struct{}

// reserve counts the values to be made. Divide first: a pair of dimensions
// that cannot be multiplied in an int does not fit either.
func (s *formulaSpace) reserve(rows, cols int) {
	if rows < 0 || cols < 0 || rows > 0 && cols > (formulaValues-s.values)/rows {
		panic(outOfSpace{})
	}
	s.values += rows * cols
}

func (s *formulaSpace) addText(n int) {
	if n > formulaText-s.text {
		panic(outOfSpace{})
	}
	s.text += n
}

func (c *ctx) newArr(rows, cols int) *Arr {
	c.e.space.reserve(rows, cols)
	return newArr(rows, cols)
}
