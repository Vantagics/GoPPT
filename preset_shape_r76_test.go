package gopresentation

import (
	"image"
	"image/color"
	"math"
	"testing"
)

// A preset shape's geometry is defined by ECMA-376: the guide formulas give
// the points and the path list gives the order they are joined in. The
// fixture next door holds the points the standard itself produces for a
// 240x160 shape, resolved from its own formulas, so the renderer is checked
// against the specification rather than against itself.

const (
	presetTestWidth  = 240
	presetTestHeight = 160
)

// presetFillPoints collects the points of the paths the shape is filled
// with — the stroke-only paths of a bevel or a cube carry no paint and are
// left out.
func presetFillPoints(o presetOutline) []fpoint {
	var pts []fpoint
	for _, part := range o.parts {
		if part.shade <= 0 {
			continue
		}
		for _, contour := range part.contours {
			pts = append(pts, contour...)
		}
	}
	return pts
}

// TestPresetGeometryMatchesECMA376 compares the geometry the renderer builds
// with the points the standard's formulas produce.
func TestPresetGeometryMatchesECMA376(t *testing.T) {
	cases := []struct {
		key   string
		shape AutoShapeType
		adj   map[string]int
		// exact says the shape's outline must carry exactly the standard's
		// points. It does not hold for the plaque, whose corners are arcs:
		// the renderer samples them, the definition names only their ends.
		exact bool
	}{
		{"mathMinus", AutoShapeMinus, nil, true},
		{"mathEqual", AutoShapeMathEqual, nil, true},
		{"mathEqual+adj1=30000,adj2=20000", AutoShapeMathEqual, map[string]int{"adj1": 30000, "adj2": 20000}, true},
		{"lightningBolt", AutoShapeLightningBolt, nil, true},
		{"flowChartDecision", AutoShapeFlowchartDecision, nil, true},
		{"frame", AutoShapeFrame, nil, true},
		{"foldedCorner", AutoShapeFoldedCorner, nil, true},
		{"bevel", AutoShapeBevel, nil, true},
		{"cube", AutoShapeCube, nil, true},
		{"plaque", AutoShapePlaque, nil, false},
		{"star10", AutoShapeStar10, nil, true},
		{"star10+adj=25000", AutoShapeStar10, map[string]int{"adj": 25000}, true},
		{"star12", AutoShapeStar12, nil, true},
		{"star16", AutoShapeStar16, nil, true},
		{"star24", AutoShapeStar24, nil, true},
		{"star32", AutoShapeStar32, nil, true},
	}
	for _, tc := range cases {
		t.Run(tc.key, func(t *testing.T) {
			want, ok := presetExpectedGeometry[tc.key]
			if !ok {
				t.Fatalf("the fixture has no entry for %q", tc.key)
			}
			outline, ok := presetShapeOutline(tc.shape, 0, 0, presetTestWidth, presetTestHeight, tc.adj)
			if !ok {
				t.Fatalf("preset %v has no geometry", tc.shape)
			}
			got := presetFillPoints(outline)
			for _, path := range want {
				for _, p := range path {
					if !presetHasPoint(got, p[0], p[1]) {
						t.Errorf("the standard's path names the point (%g, %g), which the outline does not carry", p[0], p[1])
					}
				}
			}
			if tc.exact {
				wantCount := 0
				for _, path := range want {
					wantCount += len(path)
				}
				if len(got) != wantCount {
					t.Errorf("the outline carries %d points, the standard's path %d", len(got), wantCount)
				}
			}
		})
	}
}

// presetHasPoint reports whether the outline carries a point, within a
// hundredth of a pixel.
func presetHasPoint(pts []fpoint, x, y float64) bool {
	for _, p := range pts {
		if math.Abs(p.x-x) < 0.01 && math.Abs(p.y-y) < 0.01 {
			return true
		}
	}
	return false
}

// TestPresetFrameRendersRing checks that the frame preset is drawn as a
// frame and not as the rectangle it used to fall back to.
func TestPresetFrameRendersRing(t *testing.T) {
	p, rect, opts := presetRenderFixture(t, AutoShapeFrame, nil)
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	// The wall is a twelfth of the short side, so the point just inside the
	// left edge is paint and the middle of the shape is background.
	if wall := presetPixel(img, rect, -presetTestWidth/2+4, 0); !presetIsInk(wall) {
		t.Errorf("the frame's wall = rgb(%d,%d,%d), want the shape's fill", wall.R, wall.G, wall.B)
	}
	if hole := presetPixel(img, rect, 0, 0); !presetIsBlank(hole) {
		t.Errorf("the frame's hole = rgb(%d,%d,%d), want the slide background", hole.R, hole.G, hole.B)
	}
}

// TestPresetTrapezoidRendersSloped checks that the trapezoid preset keeps
// its slope: the top edge is narrower than the bottom one.
func TestPresetTrapezoidRendersSloped(t *testing.T) {
	p, rect, opts := presetRenderFixture(t, AutoShapeTrapezoid, nil)
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	if top := presetPixel(img, rect, -presetTestWidth/2+6, -presetTestHeight/2+2); !presetIsBlank(top) {
		t.Errorf("the trapezoid's top-left corner = rgb(%d,%d,%d), want the slide background", top.R, top.G, top.B)
	}
	if bottom := presetPixel(img, rect, -presetTestWidth/2+6, presetTestHeight/2-2); !presetIsInk(bottom) {
		t.Errorf("the trapezoid's bottom-left corner = rgb(%d,%d,%d), want the shape's fill", bottom.R, bottom.G, bottom.B)
	}
}

// TestPresetTrapezoidMatchesStandard checks the trapezoid preset against the
// standard's own formula: the top edge sits ss*a/100000 in from each side,
// with a the adjustment. The preset's geometry belongs to the renderer, so
// the check runs on the pixels rather than on an internal outline.
func TestPresetTrapezoidMatchesStandard(t *testing.T) {
	const adj = 40000
	p, rect, opts := presetRenderFixture(t, AutoShapeTrapezoid, map[string]int{"adj": adj})
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	// The fixture's shape is square, so the short side is its own width and
	// the standard's inset is a share of it. The left edge slopes from the
	// top corner down to the bottom one, so a row below the top edge starts
	// a little further in.
	inset := float64(rect.Dx()) * adj / 100000
	row := rect.Min.Y + 2
	dy := float64(row - rect.Min.Y)
	want := float64(rect.Min.X) + inset - dy*inset/float64(rect.Dy())
	first := -1
	for x := rect.Min.X; x < rect.Max.X; x++ {
		c := color.NRGBAModel.Convert(img.At(x, row)).(color.NRGBA)
		if c.R > 120 && c.G < 200 && c.B < 200 {
			first = x
			break
		}
	}
	if first < 0 {
		t.Fatalf("the trapezoid's top row carries no fill")
	}
	if math.Abs(float64(first)-want) > 2 {
		t.Errorf("the top edge starts at x=%d, the standard's formula puts it at %.1f", first, want)
	}
}

// presetRenderFixture builds a slide carrying one preset shape and returns
// the presentation, the shape's pixel rectangle and the render options.
func presetRenderFixture(t *testing.T, shapeType AutoShapeType, adj map[string]int) (*Presentation, image.Rectangle, *RenderOptions) {
	t.Helper()
	fc := NewFontCache()
	opts := goldenOptions(fc)
	p := New()
	sh := NewAutoShape()
	sh.SetAutoShapeType(shapeType)
	for name, v := range adj {
		sh.SetAdjustValue(name, v)
	}
	sh.BaseShape.SetOffsetX(914400).SetOffsetY(914400)
	sh.BaseShape.SetWidth(3657600).SetHeight(3657600)
	sh.SetFill(NewFill().SetSolid(NewColor("FFFF0000")))
	p.GetActiveSlide().AddShape(sh)
	rect := emuRect(t, p, 914400, 914400, 3657600, 3657600, opts.Width)
	return p, rect, opts
}

// presetPixel reads the pixel at an offset from the shape's centre.
func presetPixel(img image.Image, rect image.Rectangle, dx, dy int) color.RGBA {
	x := rect.Min.X + rect.Dx()/2 + dx
	y := rect.Min.Y + rect.Dy()/2 + dy
	r, g, b, a := img.At(x, y).RGBA()
	return color.RGBA{uint8(r >> 8), uint8(g >> 8), uint8(b >> 8), uint8(a >> 8)}
}

// presetIsInk reports whether a pixel carries the shape's red fill.
func presetIsInk(c color.RGBA) bool {
	return c.R > 180 && c.G < 80 && c.B < 80
}

// presetIsBlank reports whether a pixel is still the white slide background.
func presetIsBlank(c color.RGBA) bool {
	return c.R > 200 && c.G > 200 && c.B > 200
}
