package render

import (
	"bytes"
	"image"
	_ "image/jpeg"
	"math"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"golang.org/x/image/draw"
)

// Recover only pictures in the requested range. Cell text holds the
// fallback label, including the description, even if a format cannot be
// decoded. Bound both the decoding work and the previews kept for drawing.
func (sh *sheet) cellPictures(list []string) []string {
	wanted := map[string][]*cell{}
	for _, at := range list {
		row, col, ok := grid.ParseCell(at)
		if !ok {
			continue
		}
		if ce := sh.cells[[2]int{row, col}]; ce != nil && ce.pictureID != "" {
			wanted[ce.pictureID] = append(wanted[ce.pictureID], ce)
		}
	}
	if len(wanted) == 0 {
		return list
	}
	budget := int64(64 << 20)
	xlsx.CellPictureData(sh.data, func(id string, b []byte) bool {
		cells := wanted[id]
		if len(cells) == 0 {
			return true
		}
		delete(wanted, id)
		cfg, format, err := image.DecodeConfig(bytes.NewReader(b))
		if err != nil || format != "png" && format != "jpeg" || cfg.Width <= 0 || cfg.Height <= 0 || cfg.Width > 32768 || cfg.Height > 32768 {
			return true
		}
		pixels := int64(cfg.Width) * int64(cfg.Height)
		if pixels > 16<<20 || pixels > budget {
			return true
		}
		budget -= pixels
		if img, _, err := image.Decode(bytes.NewReader(b)); err == nil {
			if max(cfg.Width, cfg.Height) > 256 {
				thumb := image.NewRGBA(fitPicture(img, image.Rect(0, 0, 256, 256)))
				draw.ApproxBiLinear.Scale(thumb, thumb.Bounds(), img, img.Bounds(), draw.Src, nil)
				img = thumb
			}
			for _, ce := range cells {
				ce.picture = img
			}
		}
		return len(wanted) > 0
	})
	left := list[:0]
	for _, at := range list {
		r, c, _ := grid.ParseCell(at)
		if ce := sh.cells[[2]int{r, c}]; ce == nil || ce.picture == nil {
			left = append(left, at)
		}
	}
	return left
}

func fitPicture(img image.Image, area image.Rectangle) image.Rectangle {
	size := img.Bounds().Size()
	k := min(float64(area.Dx())/float64(size.X), float64(area.Dy())/float64(size.Y))
	w, h := max(1, int(math.Round(float64(size.X)*k))), max(1, int(math.Round(float64(size.Y)*k)))
	return image.Rect(0, 0, w, h).Add(area.Min.Add(image.Pt((area.Dx()-w)/2, (area.Dy()-h)/2)))
}

func (p *painter) picture(img image.Image, x0, y0, x1, y1 int) {
	area := image.Rect(p.px(x0+p.ox), p.px(y0+p.oy), p.px(x1+p.ox), p.px(y1+p.oy)).Inset(1)
	if !area.Empty() {
		draw.ApproxBiLinear.Scale(p.img, fitPicture(img, area), img, img.Bounds(), draw.Over, nil)
	}
}
