package gopresentation

import (
	"errors"
	"math"
	"os"
	"testing"
)

// TestArcStrokeFollowsItsCurve pins the arc preset's stroke to the curve it
// describes.
//
// The renderer used to stroke an arc one segment at a time, quantising every
// joint to a whole pixel. A long shallow arc then read as a staircase: the
// ink stepped at every joint and the joints were composited twice, so the
// stroke broke up instead of following the arc.
func TestArcStrokeFollowsItsCurve(t *testing.T) {
	fc := NewFontCache()
	opts := goldenOptions(fc)

	const (
		offX   = 1000000
		offY   = 1500000
		width  = 6000000
		height = 2000000
	)
	p := New()
	sh := p.GetActiveSlide().CreateAutoShape()
	sh.SetAutoShapeType(AutoShapeArc)
	sh.BaseShape.SetOffsetX(offX).SetOffsetY(offY)
	sh.BaseShape.SetWidth(width).SetHeight(height)
	// The lower half of the ellipse: the shallow sweep that broke worst.
	sh.SetAdjustValue("adj1", 0)
	sh.SetAdjustValue("adj2", 10800000)
	sh.SetFill(NewFill().SetNoFill())
	border := NewBorder()
	border.SetSolidFill(NewColor("FF0000"))
	border.SetWidth(1)
	sh.BaseShape.SetBorder(border)

	img, err := p.SlideToImage(0, opts)
	if err != nil {
		var pe *PanicError
		if errors.As(err, &pe) {
			t.Fatalf("render: %v\n%s", err, pe.StackTrace())
		}
		t.Fatalf("render: %v", err)
	}
	if out := os.Getenv("GOPPT_ARC_PROBE"); out != "" {
		if err := writePNG(out, img); err != nil {
			t.Fatalf("write probe: %v", err)
		}
		t.Log("probe written:", out)
	}

	// The ellipse the arc rides on, in the renderer's own pixel arithmetic:
	// the shape's box is rounded to whole pixels and the arc runs on its
	// inscribed ellipse.
	layout := p.GetLayout()
	if layout == nil || layout.CX <= 0 || layout.CY <= 0 {
		t.Fatal("presentation has no usable slide size")
	}
	imgH := int(math.Round(float64(opts.Width) * float64(layout.CY) / float64(layout.CX)))
	scaleX := float64(opts.Width) / float64(layout.CX)
	scaleY := float64(imgH) / float64(layout.CY)
	toPx := func(emu int64, scale float64) int { return int(math.Round(float64(emu) * scale)) }
	cx := float64(toPx(offX, scaleX)) + float64(toPx(width, scaleX))/2
	cy := float64(toPx(offY, scaleY)) + float64(toPx(height, scaleY))/2
	rx := float64(toPx(width, scaleX)) / 2
	ry := float64(toPx(height, scaleY)) / 2

	// The ink of a red hairline on white: the green channel carries the
	// coverage, since the ink has no green in it.
	inkAt := func(x, y int) float64 {
		_, g, _, _ := img.At(x, y).RGBA()
		return 1 - float64(g)/65535
	}

	bounds := img.Bounds()
	columns := make(map[int]float64)
	total := 0.0
	minX, maxX := bounds.Max.X, bounds.Min.X
	for x := bounds.Min.X; x < bounds.Max.X; x++ {
		for y := bounds.Min.Y; y < bounds.Max.Y; y++ {
			ink := inkAt(x, y)
			if ink <= 0 {
				continue
			}
			total += ink
			columns[x] += ink
			if x < minX {
				minX = x
			}
			if x > maxX {
				maxX = x
			}
		}
	}
	if len(columns) == 0 {
		t.Fatalf("the arc drew no ink")
	}

	// A hairline spreads one column's worth of coverage over the rows it
	// crosses. A stroke that composites its joints twice puts more ink on
	// the page than the path it draws.
	ratio := total / float64(len(columns))
	if ratio > 1.15 || ratio < 0.85 {
		t.Errorf("ink per column = %.2f, want ~1.00; the stroke composites its joints", ratio)
	}

	// And the ink must ride the curve: the old staircase sat up to a pixel
	// off the arc's own line.
	worst, worstX := 0.0, 0
	for x := minX + 2; x <= maxX-2; x++ {
		var sum, weight float64
		for y := bounds.Min.Y; y < bounds.Max.Y; y++ {
			ink := inkAt(x, y)
			if ink <= 0 {
				continue
			}
			sum += float64(y) * ink
			weight += ink
		}
		if weight == 0 {
			t.Errorf("column %d carries no ink; the stroke breaks", x)
			continue
		}
		got := sum / weight
		dx := (float64(x) + 0.5 - cx) / rx
		if dx > 1 || dx < -1 {
			continue
		}
		want := cy + ry*math.Sqrt(1-dx*dx)
		if d := math.Abs(got - want); d > worst {
			worst, worstX = d, x
		}
	}
	t.Logf("worst deviation %.3fpx at x=%d; ink per column %.3f", worst, worstX, ratio)
	if worst > 0.35 {
		t.Errorf("arc stroke sits %.2fpx off its own curve (worst at x=%d); the joints are quantised", worst, worstX)
	}
}
