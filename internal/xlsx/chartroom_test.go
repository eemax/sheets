package xlsx

import (
	"math"
	"math/rand"
	"testing"
)

// labelsOf draws a chart and gives its labels as they stand.
func labelsOf(s ChartSpec) []labelBox {
	s.Font, s.div = "Calibri", 1
	d := &draw{spec: s, cells: s, whole: s, id: 1, w: float64(s.Width), h: float64(s.Height), accent: rgb(Palette[0]), face: s.Font}
	d.title()
	d.left, d.right, d.bottom = 16, 16, 28 // as body does
	if s.Type == "pie" {
		d.pie()
	} else {
		d.rate()
	}
	return d.names
}

// However the data falls, and at any size, no label of a pie or of the two
// bands stands on another, nor off the chart.
func TestLabelsNeverOnEachOther(t *testing.T) {
	r := rand.New(rand.NewSource(1))
	names := []string{"IT", "Övriga poster", "Tull", "Marknad", "Lokaler", "Frakt och spedition", "Löner", "El"}
	check := func(what string, s ChartSpec, bs []labelBox) int {
		moved := 0
		for i, b := range bs {
			if b.moved() && s.Type == "pie" {
				moved++
			}
			// Excel keeps a label inside the chart by itself, some pixels in.
			if b.x-b.w/2 < -5 || b.x+b.w/2 > float64(s.Width)+5 || b.y-b.h/2 < 0 || b.y+b.h/2 > float64(s.Height)+1 {
				t.Errorf("%s %dx%d: label %d is off the chart: %+v\n%v", what, s.Width, s.Height, b.at, b, s.Series)
			}
			for _, o := range bs[:i] {
				if x, y := b.over(o); x > 1 && y > 1 {
					t.Errorf("%s %dx%d: label %d stands on %d, by %.0f x %.0f\n%v", what, s.Width, s.Height, b.at, o.at, x, y, s.Series)
				}
			}
		}
		return moved
	}
	moved := 0
	for n := range 600 {
		size := [][2]uint{{640, 360}, {480, 300}, {900, 420}}[n%3]
		pie := ChartSpec{Type: "pie", Width: size[0], Height: size[1], Points: 2 + r.Intn(5), Series: []SeriesSpec{{Name: "S!$B$1", Values: "S!$B$2:$B$9"}}, Categories: "S!$A$2:$A$9", head: "Löner är över hälften av kostnaderna", sub: "Andel av totalen"}
		for i := range pie.Points {
			pie.CategoryText = append(pie.CategoryText, names[(i+n)%len(names)])
			pie.Series[0].Data = append(pie.Series[0].Data, math.Pow(r.Float64(), 3)*100+0.5)
		}
		moved += check("pie", pie, labelsOf(pie))

		size = [][2]uint{{640, 360}, {480, 260}, {360, 200}, {200, 150}, {900, 420}}[n%5]
		rate := ChartSpec{Type: "column", Rate: 2, Width: size[0], Height: size[1], Points: 2 + r.Intn(30), Categories: "S!$A$2:$A$9", head: "Marginalen är tillbaka efter sommaren", sub: "Omsättning, Mkr · Marginal, %",
			Series: []SeriesSpec{{Name: "S!$B$1", Values: "S!$B$2:$B$9", Text: "Omsättning"}, {Name: "S!$C$1", Values: "S!$C$2:$C$9", Text: "Marginal"}}, rateDecimals: 3}
		if n%2 == 0 {
			rate.Focus, rate.FocusSeries = FocusSeries, 0
		}
		for range rate.Points {
			rate.CategoryText = append(rate.CategoryText, "M")
			rate.Series[0].Data = append(rate.Series[0].Data, math.Round(r.Float64()*1500)+100)
			rate.Series[1].Data = append(rate.Series[1].Data, math.Round((r.Float64()*0.6-float64(n%4/3)*0.2)*1000)/1000)
		}
		check("two bands", rate, labelsOf(rate))
	}
	if moved < 50 {
		t.Errorf("%d names of a pie were moved: the test tries nothing", moved)
	}
}
