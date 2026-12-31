package engine

import "strings"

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

// afterLambda gives back the space for a call's temporaries, not its
// result. In REDUCE, before is from before the first accumulator: the
// old and new must fit together, then only the new one stays. A function
// can close over anything in the call, so give nothing back for one, or
// for an array holding one. Shared inputs may already have been paid for:
// never charge more here than was charged while making the result.
func (e *Engine) afterLambda(before formulaSpace, v Value) Value {
	if e.space == before {
		return v
	}
	switch v.Kind {
	case Func, Ref:
		return v
	case Array:
		before.values = min(e.space.values, before.values+cap(v.Arr.V))
		if before == e.space {
			return v
		}
		for i, x := range v.Arr.V {
			if i%2048 == 0 {
				e.tick(min(2048, len(v.Arr.V)-i) / 8)
			}
			switch x.Kind {
			case Func, Ref, Array:
				return v
			case Text:
				// A substring may hold on to a larger text.
				before.text = e.space.text
			}
		}
	case Text:
		if e.space.text-before.text > len(v.Str) {
			v.Str = strings.Clone(v.Str)
			before.text += len(v.Str)
		} else {
			before.text = e.space.text
		}
	}
	// Returning space must not make repeated allocations invisible to
	// the caller's time limit, even when no cells are read.
	e.tick((e.space.values-before.values)/8 + (e.space.text-before.text)/512)
	e.space = before
	return v
}
