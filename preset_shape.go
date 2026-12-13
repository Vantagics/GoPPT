package gopresentation

import (
	"image"
	"image/color"
	"math"
	"sort"
)

// ECMA-376 describes a preset geometry as a list of paths, each a set of
// contours in the shape's own coordinate space. One path is filled with the
// even-odd rule — the second contour of a frame's path is its hole — while
// separate paths are painted one over the other, which is how a cube's shaded
// faces work.
//
// presetPart is one path of a preset geometry: the contours it is made of, the
// paint it takes and whether it is stroked as well. A shade of zero means the
// path is not filled at all, which is how the definitions spell a stroke-only
// path.
type presetPart struct {
	contours [][]fpoint
	shade    float64
	stroke   bool
}

// presetOutline is the whole geometry of a preset shape: its paths, in the
// order the definition lists them.
type presetOutline struct {
	parts []presetPart
}

// presetShapeOutline returns the geometry of a preset shape in pixel
// coordinates. It reports false for the presets the renderer does not draw,
// which fall back to the generic rectangle.
func presetShapeOutline(t AutoShapeType, x, y, w, h int, adj map[string]int) (presetOutline, bool) {
	switch t {
	case AutoShapeMinus:
		return presetMathMinusOutline(x, y, w, h, adj), true
	case AutoShapeMathEqual:
		return presetMathEqualOutline(x, y, w, h, adj), true
	case AutoShapeLightningBolt:
		return presetLightningBoltOutline(x, y, w, h, adj), true
	case AutoShapeFlowchartDecision:
		return presetFlowChartDecisionOutline(x, y, w, h, adj), true
	case AutoShapeStar10:
		return presetStarOutline(10, x, y, w, h, adj), true
	case AutoShapeStar12:
		return presetStarOutline(12, x, y, w, h, adj), true
	case AutoShapeStar16:
		return presetStarOutline(16, x, y, w, h, adj), true
	case AutoShapeStar24:
		return presetStarOutline(24, x, y, w, h, adj), true
	case AutoShapeStar32:
		return presetStarOutline(32, x, y, w, h, adj), true
	case AutoShapeBevel:
		return presetBevelOutline(x, y, w, h, adj), true
	case AutoShapeCube:
		return presetCubeOutline(x, y, w, h, adj), true
	case AutoShapeFoldedCorner:
		return presetFoldedCornerOutline(x, y, w, h, adj), true
	case AutoShapePlaque:
		return presetPlaqueOutline(x, y, w, h, adj), true
	case AutoShapeFrame:
		return presetFrameOutline(x, y, w, h, adj), true
	}
	return presetOutline{}, false
}

// presetOutlineOf returns a one-path outline that is filled with the shape's
// own paint and stroked.
func presetOutlineOf(contours ...[]fpoint) presetOutline {
	return presetOutline{parts: []presetPart{{contours: contours, shade: 1, stroke: true}}}
}

// presetRectContour returns the four corners of a rectangle.
func presetRectContour(x0, y0, x1, y1 float64) []fpoint {
	return []fpoint{{x0, y0}, {x1, y0}, {x1, y1}, {x0, y1}}
}

// presetAdjValue reads a preset adjustment, falling back to the default the
// definition gives it.
func presetAdjValue(adj map[string]int, name string, def int) int {
	if adj != nil {
		if v, ok := adj[name]; ok {
			return v
		}
	}
	return def
}

// presetClamp pins a value into a range, the way the definitions' pin
// operator does.
func presetClamp(v, lo, hi int) int {
	if v < lo {
		return lo
	}
	if v > hi {
		return hi
	}
	return v
}

// presetBounds returns the bounding box of a set of contours.
func presetBounds(contours [][]fpoint) (float64, float64, float64, float64) {
	first := true
	var minX, minY, maxX, maxY float64
	for _, pts := range contours {
		for _, p := range pts {
			if first {
				minX, minY, maxX, maxY = p.x, p.y, p.x, p.y
				first = false
				continue
			}
			if p.x < minX {
				minX = p.x
			}
			if p.x > maxX {
				maxX = p.x
			}
			if p.y < minY {
				minY = p.y
			}
			if p.y > maxY {
				maxY = p.y
			}
		}
	}
	return minX, minY, maxX, maxY
}

// fillPresetOutline paints a preset geometry: each path in turn, with the
// shape's own paint.
func (r *renderer) fillPresetOutline(o presetOutline, fill *Fill, box image.Rectangle) {
	if fill == nil || fill.Type == FillNone {
		return
	}
	paint, ok := r.shapePaintSampler(fill, box)
	if !ok {
		r.renderFill(fill, box)
		return
	}
	for _, part := range o.parts {
		if part.shade <= 0 {
			continue
		}
		r.fillPresetPart(part, paint, box)
	}
}

// fillPresetPart paints one path of a preset geometry. The contours of a
// path are filled with the even-odd rule, so a path with two contours is a
// shape with a hole.
//
// The row is walked as four sub-rows, and a sub-row collects the places
// where the contours cross it and paints the spans between them. The cost is
// therefore the edges of the shape plus the pixels it covers, not the pixels
// times the edges — a 64-point star would cost a pixel test against every
// edge under the sampling rule.
func (r *renderer) fillPresetPart(part presetPart, paint func(float64, float64) color.RGBA, box image.Rectangle) {
	minX, minY, maxX, maxY := presetBounds(part.contours)
	if minX > maxX {
		return
	}
	const S = 4
	bounds := r.img.Bounds()
	width := int(maxX-minX) + 2
	cov := make([]float64, width)
	var xs []float64
	for py := int(minY); py <= int(maxY); py++ {
		if py < bounds.Min.Y || py >= bounds.Max.Y {
			continue
		}
		for i := range cov {
			cov[i] = 0
		}
		for sy := 0; sy < S; sy++ {
			fy := float64(py) + (float64(sy)+0.5)/S
			xs = presetCrossings(part.contours, fy, xs[:0])
			if len(xs) < 2 {
				continue
			}
			sort.Float64s(xs)
			for i := 0; i+1 < len(xs); i += 2 {
				x0, x1 := xs[i], xs[i+1]
				lo := int(math.Floor(x0))
				hi := int(math.Ceil(x1))
				for px := lo; px < hi; px++ {
					if px < int(minX) || px > int(maxX) {
						continue
					}
					a := math.Max(x0, float64(px))
					b := math.Min(x1, float64(px)+1)
					if b > a {
						cov[px-int(minX)] += (b - a) / S
					}
				}
			}
		}
		for i, c := range cov {
			if c <= 0 {
				continue
			}
			px := int(minX) + i
			if px < bounds.Min.X || px >= bounds.Max.X {
				continue
			}
			col := paint(float64(px)-float64(box.Min.X), float64(py)-float64(box.Min.Y))
			col = presetShadeColor(col, part.shade)
			a := float64(col.A) * c
			if a > 255 {
				a = 255
			}
			col.A = uint8(a)
			r.blendPixel(px, py, col)
		}
	}
}

// presetCrossings returns the x values where the contours cross a horizontal
// line, which is where the even-odd rule changes state. The slice is reused
// between calls so a filled shape does not allocate per row.
func presetCrossings(contours [][]fpoint, fy float64, buf []float64) []float64 {
	for _, pts := range contours {
		j := len(pts) - 1
		for i := 0; i < len(pts); i++ {
			pi, pj := pts[i], pts[j]
			if (pi.y > fy) != (pj.y > fy) {
				buf = append(buf, (pj.x-pi.x)*(fy-pi.y)/(pj.y-pi.y)+pi.x)
			}
			j = i
		}
	}
	return buf
}

// strokePresetOutline strokes the paths of a preset geometry that the
// definition strokes.
func (r *renderer) strokePresetOutline(o presetOutline, c color.RGBA, pw int, style BorderStyle) {
	for _, part := range o.parts {
		if !part.stroke {
			continue
		}
		for _, pts := range part.contours {
			if len(pts) < 2 {
				continue
			}
			if style == BorderDash || style == BorderDot {
				r.drawDashedPolylineAA(pts, c, pw, style)
				continue
			}
			r.strokeOpenPath(pts, c, pw, true)
		}
	}
}

// presetShadeColor applies a preset's fill modifier to a colour. The
// definitions lighten or darken a face with lumMod, which the renderer
// approximates by scaling the colour's channels.
func presetShadeColor(c color.RGBA, shade float64) color.RGBA {
	if shade == 1 {
		return c
	}
	out := c
	out.R = uint8(math.Min(255, float64(c.R)*shade))
	out.G = uint8(math.Min(255, float64(c.G)*shade))
	out.B = uint8(math.Min(255, float64(c.B)*shade))
	return out
}

// The fill modifiers the preset definitions use for a shaded face.
const (
	presetShadeLighten     = 1.10
	presetShadeLightenLess = 1.05
	presetShadeDarken      = 0.75
	presetShadeDarkenLess  = 0.80
)

// presetArcPoints returns the points of an arc. The angles are in 60000ths
// of a degree, measured clockwise from the positive x axis in a y-down
// space, and a negative sweep runs counterclockwise on screen.
func presetArcPoints(cx, cy, wR, hR float64, stAng, swAng int, steps int) []fpoint {
	if steps < 2 {
		steps = 2
	}
	pts := make([]fpoint, 0, steps+1)
	start := float64(stAng) / 60000.0 * math.Pi / 180
	sweep := float64(swAng) / 60000.0 * math.Pi / 180
	for i := 0; i <= steps; i++ {
		a := start + sweep*float64(i)/float64(steps)
		pts = append(pts, fpoint{cx + wR*math.Cos(a), cy + hR*math.Sin(a)})
	}
	return pts
}
