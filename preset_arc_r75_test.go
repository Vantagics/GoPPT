package gopresentation

import (
	"bytes"
	"image"
	"image/color"
	"testing"
)

// maclaw's slide templates draw rings, arc segments and progress wedges with
// the donut, blockArc and pie presets. The renderer had no branch for any of
// them, so a preview fell through to the generic rectangle fill and the shape
// came out as a box. These tests pin the ECMA-376 geometry: the thickness
// adjustment is a share of the shape's short side, the angles are in 60000ths
// of a degree and sweep clockwise from east, and the hole is a uniformly
// scaled copy of the outer ellipse.

// sectorShape builds a slide carrying one sector-shaped preset and returns
// the presentation, the shape's pixel rectangle and the render options. The
// shape is a 4" square an inch from the top-left corner of a 4:3 slide, so
// at 640px wide it is 256px across and its centre sits at (192, 192) with an
// outer radius of 128px.
func sectorShape(t *testing.T, shapeType AutoShapeType, adj map[string]int) (*Presentation, image.Rectangle, *RenderOptions) {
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

// sectorPixel reads the pixel at an offset from the shape's centre.
func sectorPixel(img image.Image, rect image.Rectangle, dx, dy int) color.RGBA {
	x := rect.Min.X + rect.Dx()/2 + dx
	y := rect.Min.Y + rect.Dy()/2 + dy
	r, g, b, a := img.At(x, y).RGBA()
	return color.RGBA{uint8(r >> 8), uint8(g >> 8), uint8(b >> 8), uint8(a >> 8)}
}

// isSectorInk reports whether a pixel carries the shape's red fill.
func isSectorInk(c color.RGBA) bool {
	return c.R > 180 && c.G < 80 && c.B < 80
}

// isSectorBlank reports whether a pixel is still the white slide background.
func isSectorBlank(c color.RGBA) bool {
	return c.R > 200 && c.G > 200 && c.B > 200
}

// isSectorBlue reports whether a pixel carries the blue fill of the reloaded
// block arc.
func isSectorBlue(c color.RGBA) bool {
	return c.B > 180 && c.R < 80 && c.G < 80
}

// TestDonutRendersRing checks the donut preset: a ring whose hole is half the
// outer radius. The default thickness is 25% of the shape's short side, so
// the hole reaches from the centre out to 64px, and the band runs from 64px
// to 128px.
func TestDonutRendersRing(t *testing.T) {
	p, rect, opts := sectorShape(t, AutoShapeDonut, nil)
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	// Inside the band, on the right-hand side of the ring.
	if band := sectorPixel(img, rect, 96, 0); !isSectorInk(band) {
		t.Errorf("ring band = rgb(%d,%d,%d), want the shape's fill", band.R, band.G, band.B)
	}
	// The hole at the centre must stay empty.
	if hole := sectorPixel(img, rect, 0, 0); !isSectorBlank(hole) {
		t.Errorf("hole = rgb(%d,%d,%d), want the slide background", hole.R, hole.G, hole.B)
	}
	// Outside the ellipse entirely.
	if out := sectorPixel(img, rect, -120, -120); !isSectorBlank(out) {
		t.Errorf("outside the ellipse = rgb(%d,%d,%d), want the slide background", out.R, out.G, out.B)
	}
}

// TestDonutThicknessAdjustment checks the thickness adjustment: 50% closes
// the ring into a disc, 0% leaves no hole at all.
func TestDonutThicknessAdjustment(t *testing.T) {
	for _, tc := range []struct {
		name     string
		adj      int
		wantHole bool
	}{
		{"closed ring", 50000, false},
		{"solid disc", 0, false},
		{"default hole", 25000, true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			p, rect, opts := sectorShape(t, AutoShapeDonut, map[string]int{"adj": tc.adj})
			img, err := p.SlideToImage(0, opts)
			if err != nil {
				t.Fatalf("render: %v", err)
			}
			centre := sectorPixel(img, rect, 0, 0)
			if tc.wantHole {
				if !isSectorBlank(centre) {
					t.Errorf("centre = rgb(%d,%d,%d), want the hole to be empty", centre.R, centre.G, centre.B)
				}
				return
			}
			if !isSectorInk(centre) {
				t.Errorf("centre = rgb(%d,%d,%d), want the ring to be closed", centre.R, centre.G, centre.B)
			}
		})
	}
}

// TestBlockArcRendersTopHalf checks the blockArc preset with its default
// adjustments: a half ring from 180° to 0°, swept clockwise, which is the
// top half of the ellipse.
func TestBlockArcRendersTopHalf(t *testing.T) {
	p, rect, opts := sectorShape(t, AutoShapeBlockArc, nil)
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	if top := sectorPixel(img, rect, 0, -96); !isSectorInk(top) {
		t.Errorf("top of the arc = rgb(%d,%d,%d), want the shape's fill", top.R, top.G, top.B)
	}
	if bottom := sectorPixel(img, rect, 0, 96); !isSectorBlank(bottom) {
		t.Errorf("bottom of the arc = rgb(%d,%d,%d), want the slide background", bottom.R, bottom.G, bottom.B)
	}
}

// TestBlockArcAngleAdjustment checks that the start and end angles are
// honoured: a quarter turn from 0° to 90° covers the south-east quadrant.
func TestBlockArcAngleAdjustment(t *testing.T) {
	p, rect, opts := sectorShape(t, AutoShapeBlockArc, map[string]int{
		"adj1": 0,
		"adj2": 5400000, // 90°
		"adj3": 25000,
	})
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	if se := sectorPixel(img, rect, 68, 68); !isSectorInk(se) {
		t.Errorf("south-east of the arc = rgb(%d,%d,%d), want the shape's fill", se.R, se.G, se.B)
	}
	if nw := sectorPixel(img, rect, -68, -68); !isSectorBlank(nw) {
		t.Errorf("north-west of the arc = rgb(%d,%d,%d), want the slide background", nw.R, nw.G, nw.B)
	}
}

// TestPieRendersSector checks the pie preset with its default adjustments:
// a solid sector from 0° to 270°, swept clockwise, which leaves the
// north-east quadrant empty.
func TestPieRendersSector(t *testing.T) {
	p, rect, opts := sectorShape(t, AutoShapePie, nil)
	img, err := p.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	if bottom := sectorPixel(img, rect, 0, 96); !isSectorInk(bottom) {
		t.Errorf("bottom of the sector = rgb(%d,%d,%d), want the shape's fill", bottom.R, bottom.G, bottom.B)
	}
	if ne := sectorPixel(img, rect, 68, -68); !isSectorBlank(ne) {
		t.Errorf("north-east of the sector = rgb(%d,%d,%d), want the slide background", ne.R, ne.G, ne.B)
	}
}

// TestSectorPresetsRoundTrip checks that the presets and their adjustments
// survive a save and a load, and that the reloaded deck still renders the
// ring rather than a box.
func TestSectorPresetsRoundTrip(t *testing.T) {
	p := New()
	donut := NewAutoShape()
	donut.SetAutoShapeType(AutoShapeDonut)
	donut.SetAdjustValue("adj", 30000)
	donut.BaseShape.SetOffsetX(914400).SetOffsetY(914400)
	donut.BaseShape.SetWidth(3657600).SetHeight(3657600)
	donut.SetFill(NewFill().SetSolid(NewColor("FFFF0000")))
	p.GetActiveSlide().AddShape(donut)

	arc := NewAutoShape()
	arc.SetAutoShapeType(AutoShapeBlockArc)
	arc.SetAdjustValue("adj1", 16200000)
	arc.SetAdjustValue("adj2", 5400000)
	arc.SetAdjustValue("adj3", 20000)
	arc.BaseShape.SetOffsetX(4572000).SetOffsetY(914400)
	arc.BaseShape.SetWidth(3657600).SetHeight(3657600)
	arc.SetFill(NewFill().SetSolid(NewColor("FF0000FF")))
	p.GetActiveSlide().AddShape(arc)

	data := writeToBytes(t, p)
	pres, err := (&PPTXReader{}).ReadFromReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatalf("read package: %v", err)
	}
	shapes := pres.GetAllSlides()[0].GetShapes()
	if len(shapes) != 2 {
		t.Fatalf("shape count = %d, want 2", len(shapes))
	}
	got, ok := shapes[0].(*AutoShape)
	if !ok {
		t.Fatalf("shape type %T, want *AutoShape", shapes[0])
	}
	if got.shapeType != AutoShapeDonut {
		t.Fatalf("shapeType = %v, want AutoShapeDonut", got.shapeType)
	}
	if got.adjustValues["adj"] != 30000 {
		t.Fatalf("donut adj = %d, want 30000", got.adjustValues["adj"])
	}
	gotArc, ok := shapes[1].(*AutoShape)
	if !ok {
		t.Fatalf("shape type %T, want *AutoShape", shapes[1])
	}
	if gotArc.shapeType != AutoShapeBlockArc {
		t.Fatalf("shapeType = %v, want AutoShapeBlockArc", gotArc.shapeType)
	}
	if gotArc.adjustValues["adj1"] != 16200000 || gotArc.adjustValues["adj2"] != 5400000 || gotArc.adjustValues["adj3"] != 20000 {
		t.Fatalf("blockArc adjustments = %v, want adj1=16200000 adj2=5400000 adj3=20000", gotArc.adjustValues)
	}

	opts := goldenOptions(NewFontCache())
	img, err := pres.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render reloaded deck: %v", err)
	}
	donutRect := emuRect(t, pres, 914400, 914400, 3657600, 3657600, opts.Width)
	// A 30% thickness leaves a hole with 40% of the outer radius.
	if hole := sectorPixel(img, donutRect, 0, 0); !isSectorBlank(hole) {
		t.Errorf("reloaded donut hole = rgb(%d,%d,%d), want the slide background", hole.R, hole.G, hole.B)
	}
	if band := sectorPixel(img, donutRect, 100, 0); !isSectorInk(band) {
		t.Errorf("reloaded donut band = rgb(%d,%d,%d), want the shape's fill", band.R, band.G, band.B)
	}
	arcRect := emuRect(t, pres, 4572000, 914400, 3657600, 3657600, opts.Width)
	// The arc runs from 270° (north) clockwise to 90° (south), so the right
	// half of the ring is filled and the left half is not.
	if east := sectorPixel(img, arcRect, 100, 0); !isSectorBlue(east) {
		t.Errorf("reloaded arc right = rgb(%d,%d,%d), want the shape's fill", east.R, east.G, east.B)
	}
	if west := sectorPixel(img, arcRect, -100, 0); !isSectorBlank(west) {
		t.Errorf("reloaded arc left = rgb(%d,%d,%d), want the slide background", west.R, west.G, west.B)
	}
}
