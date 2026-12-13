package gopresentation

import (
	"errors"
	"image"
	"image/color"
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

// TestVerticalPathIsNotASingleDot pins the degenerate path: a path that
// runs straight up or down has no columns for the per-column solver, and
// the stroke must still be a line rather than one dot.
func TestVerticalPathIsNotASingleDot(t *testing.T) {
	img := image.NewRGBA(image.Rect(0, 0, 40, 40))
	r := &renderer{img: img}
	ink := color.RGBA{R: 0, G: 0, B: 0, A: 255}
	r.drawWuPath([]fpoint{{20, 5}, {20, 35}}, ink)
	inked := 0
	for y := 0; y < 40; y++ {
		if img.RGBAAt(20, y).A > 0 {
			inked++
		}
	}
	if inked < 20 {
		t.Errorf("the vertical stroke covers %d rows of the column, want the line it is", inked)
	}
}

// TestWideArcStrokeKeepsItsWidth pins the wide stroke: the band around the
// path is filled as one polygon, so the stroke keeps its width where the
// path turns.
//
// A band per segment thinned out where consecutive segments ran almost
// parallel, which is exactly where an arc leaves its baseline: the stroke
// faded into a hairline for the last few pixels of the sweep.
func TestWideArcStrokeKeepsItsWidth(t *testing.T) {
	fc := NewFontCache()
	// The template's own scale: a 13.33in slide at 2400px and a 3pt rule.
	// The defect this pins is a fraction of a pixel at the golden scale.
	opts := DefaultRenderOptions()
	opts.Width = 2400
	opts.FontCache = fc

	// A shallow rule: 10.9in wide with a 0.1in sagitta, the shape the
	// templates draw. A deep arc turns gently enough that the band never
	// degenerates.
	const (
		offX     = 640080  // 0.7in
		offY     = 1737360 // 1.9in
		width    = 9966960 // 10.9in
		height   = 182880  // 0.2in
		borderPt = 3
	)
	p := New()
	p.GetLayout().SetLayout(LayoutScreen16x9)
	sh := p.GetActiveSlide().CreateAutoShape()
	sh.SetAutoShapeType(AutoShapeArc)
	sh.BaseShape.SetOffsetX(offX).SetOffsetY(offY)
	sh.BaseShape.SetWidth(width).SetHeight(height)
	sh.SetAdjustValue("adj1", 0)
	sh.SetAdjustValue("adj2", 10800000)
	sh.SetFill(NewFill().SetNoFill())
	border := NewBorder()
	border.SetSolidFill(NewColor("FF0000"))
	border.SetWidth(borderPt)
	sh.BaseShape.SetBorder(border)

	img, err := p.SlideToImage(0, opts)
	if err != nil {
		var pe *PanicError
		if errors.As(err, &pe) {
			t.Fatalf("render: %v\n%s", err, pe.StackTrace())
		}
		t.Fatalf("render: %v", err)
	}

	layout := p.GetLayout()
	scaleX := float64(opts.Width) / float64(layout.CX)
	pw := maxInt(int(float64(borderPt)*12700.0*scaleX), 1)

	inkAt := func(x, y int) float64 {
		_, g, _, _ := img.At(x, y).RGBA()
		return 1 - float64(g)/65535
	}

	// The stroke's width, measured over the columns where the arc runs
	// along its baseline — the ends carry the cap, not the width.
	minX, maxX := img.Bounds().Max.X, img.Bounds().Min.X
	for x := img.Bounds().Min.X; x < img.Bounds().Max.X; x++ {
		for y := img.Bounds().Min.Y; y < img.Bounds().Max.Y; y++ {
			if inkAt(x, y) > 0 {
				if x < minX {
					minX = x
				}
				if x > maxX {
					maxX = x
				}
			}
		}
	}
	if maxX <= minX {
		t.Fatal("the arc drew no ink")
	}
	// No column of the sweep may collapse to a hairline. A band drawn per
	// segment degenerates where consecutive segments run almost parallel —
	// exactly where the arc leaves its baseline — and the stroke thins out
	// there, sometimes breaking away from the rest of the line.
	//
	// The ink is measured around the curve itself, so the cap that reaches
	// past the arc's own end is not counted.
	imgH := int(math.Round(float64(opts.Width) * float64(layout.CY) / float64(layout.CX)))
	scaleY := float64(imgH) / float64(layout.CY)
	toPx := func(emu int64, scale float64) int { return int(math.Round(float64(emu) * scale)) }
	cx := float64(toPx(offX, scaleX)) + float64(toPx(width, scaleX))/2
	cy := float64(toPx(offY, scaleY)) + float64(toPx(height, scaleY))/2
	rx := float64(toPx(width, scaleX)) / 2
	ry := float64(toPx(height, scaleY)) / 2

	thinnest, thinnestX := math.Inf(1), 0
	for x := minX; x <= maxX; x++ {
		dx := (float64(x) + 0.5 - cx) / rx
		if dx > 1 || dx < -1 {
			continue
		}
		y := cy + ry*math.Sqrt(1-dx*dx)
		top := int(math.Floor(y - float64(pw)/2 - 2))
		bottom := int(math.Ceil(y + float64(pw)/2 + 2))
		ink := 0.0
		for row := top; row <= bottom; row++ {
			if row < img.Bounds().Min.Y || row >= img.Bounds().Max.Y {
				continue
			}
			ink += inkAt(x, row)
		}
		if ink < thinnest {
			thinnest, thinnestX = ink, x
		}
	}
	t.Logf("stroke width %dpx, thinnest column %.2fpx at x=%d", pw, thinnest, thinnestX)
	if thinnest < 0.6*float64(pw) {
		t.Errorf("thinnest column of the sweep carries %.2fpx of ink, want >= %.2fpx "+
			"(a %dpx stroke); the band thins out where the arc leaves its baseline",
			thinnest, 0.6*float64(pw), pw)
	}
}
