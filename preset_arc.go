package gopresentation

import (
	"image"
	"image/color"
	"math"
)

// The preset geometries built from an elliptical sector — the donut and
// the block arc — are what slide templates reach for when they draw a ring or
// an arc segment. PowerPoint defines them in ECMA-376 with two adjustment
// families:
//
//   - a thickness, in 1/1000 of a percent of the shape's short side
//     (25000 = 25%), and
//   - a pair of angles, in 60000ths of a degree, swept clockwise from the
//     positive x axis — 0° points east and 90° points south, because the y
//     axis grows downwards.
//
//   - donut:    adj  = ring thickness (default 25000)
//   - blockArc: adj1 = start angle (default 10800000 = 180°)
//               adj2 = end angle   (default 0)
//               adj3 = ring thickness (default 25000)
//
// The thickness is dr = thickness·ss with ss the short side of the bounding
// box, and the hole it leaves has radius r − dr where r = ss/2. The hole is
// therefore a uniformly scaled copy of the outer ellipse: its radii are
// (1 − 2·thickness) of the outer ones.

// presetAngleUnits is the OOXML angle unit: 60000ths of a degree.
const presetAngleUnits = 60000

// The default adjustment values of the two ring presets, in the units the
// file carries them in.
const (
	presetDonutThickness = 25000
	presetBlockArcStart  = 10800000
	presetBlockArcEnd    = 0
	presetBlockArcThick  = 25000
)

// presetThicknessMax is the largest thickness a preset accepts: at 50% the
// ring closes and no hole is left.
const presetThicknessMax = 50000

// arcFamily is the geometry shared by the sector-shaped presets: an ellipse,
// optionally with a hole in it, cut down to a swept angle.
type arcFamily struct {
	cx, cy float64 // centre of the inscribed ellipse
	rx, ry float64 // outer radii
	hole   float64 // inner radii as a fraction of the outer ones; 1 = solid
	start  float64 // start angle in radians, clockwise from east
	sweep  float64 // swept angle in radians, clockwise
}

// donutGeometry returns the geometry of the donut preset: a full ring.
func donutGeometry(x, y, w, h int, adj map[string]int) arcFamily {
	rx, ry := float64(w)/2, float64(h)/2
	return arcFamily{
		cx:    float64(x) + rx,
		cy:    float64(y) + ry,
		rx:    rx,
		ry:    ry,
		hole:  presetHoleFactor(adj, "adj", presetDonutThickness),
		start: 0,
		sweep: 2 * math.Pi,
	}
}

// blockArcGeometry returns the geometry of the blockArc preset: a ring cut
// down to the swept angle.
func blockArcGeometry(x, y, w, h int, adj map[string]int) arcFamily {
	start, end := presetBlockArcStart, presetBlockArcEnd
	thickness := presetBlockArcThick
	if adj != nil {
		if v, ok := adj["adj1"]; ok {
			start = v
		}
		if v, ok := adj["adj2"]; ok {
			end = v
		}
		if v, ok := adj["adj3"]; ok {
			thickness = v
		}
	}
	rx, ry := float64(w)/2, float64(h)/2
	st, sweep := presetSweep(start, end)
	return arcFamily{
		cx:    float64(x) + rx,
		cy:    float64(y) + ry,
		rx:    rx,
		ry:    ry,
		hole:  presetHoleFactorValue(thickness),
		start: st,
		sweep: sweep,
	}
}

// presetHoleFactor reads a thickness adjustment and returns the factor the
// inner radii carry.
func presetHoleFactor(adj map[string]int, name string, def int) float64 {
	if adj != nil {
		if v, ok := adj[name]; ok {
			return presetHoleFactorValue(v)
		}
	}
	return presetHoleFactorValue(def)
}

// presetHoleFactorValue converts a thickness in 1/1000 of a percent into the
// factor the inner radii carry: a thickness of 25% leaves a hole with half the
// outer radius.
func presetHoleFactorValue(thickness int) float64 {
	if thickness < 0 {
		thickness = 0
	}
	if thickness > presetThicknessMax {
		thickness = presetThicknessMax
	}
	return 1 - 2*float64(thickness)/100000
}

// presetSweep converts a pair of OOXML angles into a start angle and a
// clockwise sweep. The sweep runs forward from the start to the end; equal
// angles mean a full turn, as they do for the arc preset.
func presetSweep(startUnits, endUnits int) (float64, float64) {
	start := float64(startUnits) / presetAngleUnits * math.Pi / 180
	end := float64(endUnits) / presetAngleUnits * math.Pi / 180
	sweep := end - start
	for sweep <= 0 {
		sweep += 2 * math.Pi
	}
	return start, sweep
}

// fillArcFamily paints a sector-shaped preset: the shape's own paint over the
// part of the ellipse its sweep covers.
func (r *renderer) fillArcFamily(f arcFamily, fill *Fill, box image.Rectangle) {
	paint, ok := r.shapePaintSampler(fill, box)
	if !ok {
		// A fill the sampler cannot describe falls back to the generic fill
		// path, exactly as the other shapes do.
		r.renderFill(fill, box)
		return
	}
	if f.rx <= 0 || f.ry <= 0 {
		return
	}
	const S = 4
	bounds := r.img.Bounds()
	for py := box.Min.Y; py < box.Max.Y; py++ {
		if py < bounds.Min.Y || py >= bounds.Max.Y {
			continue
		}
		for px := box.Min.X; px < box.Max.X; px++ {
			if px < bounds.Min.X || px >= bounds.Max.X {
				continue
			}
			n := 0
			for sy := 0; sy < S; sy++ {
				fyy := float64(py) + (float64(sy)+0.5)/S
				for sx := 0; sx < S; sx++ {
					fxx := float64(px) + (float64(sx)+0.5)/S
					if arcFamilyInside(f, fxx, fyy) {
						n++
					}
				}
			}
			if n == 0 {
				continue
			}
			c := paint(float64(px)-float64(box.Min.X), float64(py)-float64(box.Min.Y))
			c.A = uint8(int(c.A) * n / (S * S))
			r.blendPixel(px, py, c)
		}
	}
}

// arcFamilyPaint returns the paint colour at a point of the shape's box,
// addressed in box-local coordinates. The second result is false for a fill
// the sampler cannot describe.
func (r *renderer) shapePaintSampler(fill *Fill, box image.Rectangle) (func(x, y float64) color.RGBA, bool) {
	if fill == nil {
		return nil, false
	}
	switch fill.Type {
	case FillSolid:
		c := r.scaleAlpha(argbToRGBA(fill.Color))
		return func(float64, float64) color.RGBA { return c }, true
	case FillGradientLinear:
		return r.linearGradientPaint(fill, box)
	case FillGradientPath:
		return r.pathGradientPaint(fill, box)
	}
	return nil, false
}

// linearGradientPaint samples a linear gradient the way fillGradientLinear
// spreads it: the ramp runs along the gradient's own axis across the shape's
// box.
func (r *renderer) linearGradientPaint(fill *Fill, box image.Rectangle) (func(x, y float64) color.RGBA, bool) {
	pos, cols := gradientStopsRGBA(fill)
	if pos == nil {
		return nil, false
	}
	w := float64(box.Dx())
	h := float64(box.Dy())
	if w <= 0 || h <= 0 {
		return nil, false
	}
	// Two-stop gradients take PowerPoint's eased gamma-2.2 path; three or
	// more stops stay in plain sRGB space (see gradEasedRamp).
	var ramp [][4]uint8
	if len(pos) == 2 && pos[1] > pos[0] {
		ramp = gradEasedRamp(cols[0], cols[1])
	}
	rad := float64(fill.Rotation) * math.Pi / 180
	cosA, sinA := math.Cos(rad), math.Sin(rad)
	cx, cy := w/2, h/2
	maxProj := math.Abs(cx*cosA) + math.Abs(cy*sinA)
	if maxProj < 1 {
		maxProj = 1
	}
	invMaxProj := 1 / (2 * maxProj)
	return func(px, py float64) color.RGBA {
		t := ((px-cx)*cosA + (py-cy)*sinA + maxProj) * invMaxProj
		if t < 0 {
			t = 0
		} else if t > 1 {
			t = 1
		}
		var out [4]uint8
		if ramp != nil {
			seg := (t - pos[0]) / (pos[1] - pos[0])
			if seg < 0 {
				seg = 0
			} else if seg > 1 {
				seg = 1
			}
			out = ramp[int(seg*4096.0+0.5)]
		} else {
			out = gradStopColor(pos, cols, t)
		}
		return color.RGBA{out[0], out[1], out[2], out[3]}
	}, true
}

// pathGradientPaint samples a path gradient over the shape's box, following
// the model fillPolygonPathGradient uses.
func (r *renderer) pathGradientPaint(fill *Fill, box image.Rectangle) (func(x, y float64) color.RGBA, bool) {
	pos, cols := gradientStopsRGBA(fill)
	if pos == nil || box.Dx() <= 0 || box.Dy() <= 0 {
		return nil, false
	}
	g := pathGradientGeometry(float64(box.Dx()), float64(box.Dy()), fill)
	return func(px, py float64) color.RGBA {
		out := gradStopColor(pos, cols, pathGradientT(g, px+0.5, py+0.5))
		return color.RGBA{out[0], out[1], out[2], out[3]}
	}, true
}

// arcFamilyInside reports whether a point lies in the shape: inside the outer
// ellipse, outside the hole and within the swept angle.
func arcFamilyInside(f arcFamily, px, py float64) bool {
	if f.rx <= 0 || f.ry <= 0 {
		return false
	}
	dx := (px - f.cx) / f.rx
	dy := (py - f.cy) / f.ry
	d2 := dx*dx + dy*dy
	if d2 > 1 {
		return false
	}
	if f.hole < 1 && d2 < f.hole*f.hole {
		return false
	}
	if f.sweep < 2*math.Pi {
		ang := math.Atan2(dy, dx)
		if ang < 0 {
			ang += 2 * math.Pi
		}
		rel := ang - f.start
		for rel < 0 {
			rel += 2 * math.Pi
		}
		if rel > f.sweep {
			return false
		}
	}
	return true
}

// drawArcFamilyBorder strokes the outline of a sector-shaped preset: the
// outer arc, the radial edges and, for a ring, the inner arc.
func (r *renderer) drawArcFamilyBorder(f arcFamily, bc color.RGBA, pw int) {
	if f.rx <= 0 || f.ry <= 0 {
		return
	}
	if f.hole < 1 && f.sweep >= 2*math.Pi {
		// A donut has two closed outlines and no radial edges.
		r.strokeOpenPath(arcFamilyEllipse(f, 1), bc, pw, true)
		r.strokeOpenPath(arcFamilyEllipse(f, f.hole), bc, pw, true)
		return
	}
	r.strokeOpenPath(arcFamilyOutline(f), bc, pw, true)
}

// arcFamilyEllipse returns the closed outline of the ellipse scaled by k.
func arcFamilyEllipse(f arcFamily, k float64) []fpoint {
	steps := arcFamilySteps(2 * math.Pi)
	pts := make([]fpoint, 0, steps+1)
	for i := 0; i <= steps; i++ {
		a := 2 * math.Pi * float64(i) / float64(steps)
		pts = append(pts, fpoint{f.cx + f.rx*k*math.Cos(a), f.cy + f.ry*k*math.Sin(a)})
	}
	return pts
}

// arcFamilyOutline returns the closed outline of the shape: the outer arc,
// the radial edges and — for a ring — the inner arc.
func arcFamilyOutline(f arcFamily) []fpoint {
	steps := arcFamilySteps(f.sweep)
	pts := make([]fpoint, 0, 2*steps+4)
	for i := 0; i <= steps; i++ {
		a := f.start + f.sweep*float64(i)/float64(steps)
		pts = append(pts, fpoint{f.cx + f.rx*math.Cos(a), f.cy + f.ry*math.Sin(a)})
	}
	if f.hole < 1 {
		// The radial edge down to the inner radius, the inner arc back, and
		// the radial edge out again.
		a := f.start + f.sweep
		pts = append(pts, fpoint{f.cx + f.rx*f.hole*math.Cos(a), f.cy + f.ry*f.hole*math.Sin(a)})
		for i := steps; i >= 0; i-- {
			a := f.start + f.sweep*float64(i)/float64(steps)
			pts = append(pts, fpoint{f.cx + f.rx*f.hole*math.Cos(a), f.cy + f.ry*f.hole*math.Sin(a)})
		}
		pts = append(pts, fpoint{f.cx + f.rx*math.Cos(f.start), f.cy + f.ry*math.Sin(f.start)})
	} else {
		// A solid sector closes through the centre.
		pts = append(pts, fpoint{f.cx, f.cy})
	}
	return pts
}

// arcFamilySteps is the number of segments one arc is drawn with: a full turn
// gets 180, a shorter sweep proportionally fewer.
func arcFamilySteps(sweep float64) int {
	steps := int(math.Abs(sweep) / (2 * math.Pi) * 180)
	if steps < 24 {
		steps = 24
	}
	return steps
}
