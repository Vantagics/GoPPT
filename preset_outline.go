package gopresentation

import "math"

// The geometries below follow the ECMA-376 preset definitions: the guide
// formulas (gdLst) give the points, the path list (pathLst) gives the order
// they are joined in, and the adjustment list (avLst) says what the defaults
// are. A shape's own coordinate space runs from l=0 to r=w and t=0 to b=h,
// with ss the short side, hc and vc the centre.

// presetMathMinusOutline draws the mathMinus preset: a bar across the middle
// of the shape, its height set by adj1.
func presetMathMinusOutline(x, y, w, h int, adj map[string]int) presetOutline {
	a1 := presetClamp(presetAdjValue(adj, "adj1", 23520), 0, 100000)
	dy1 := float64(h) * float64(a1) / 200000
	dx1 := float64(w) * 73490 / 200000
	cx := float64(x) + float64(w)/2
	cy := float64(y) + float64(h)/2
	return presetOutlineOf(presetRectContour(cx-dx1, cy-dy1, cx+dx1, cy+dy1))
}

// presetMathEqualOutline draws the mathEqual preset: two bars, the upper one
// set by adj1 and the lower one by adj2.
func presetMathEqualOutline(x, y, w, h int, adj map[string]int) presetOutline {
	a1 := presetClamp(presetAdjValue(adj, "adj1", 23520), 0, 36745)
	mAdj2 := 100000 - (2*a1 + 1)
	a2 := presetClamp(presetAdjValue(adj, "adj2", 11760), 0, mAdj2)
	dy1 := float64(h) * float64(a1) / 100000
	dy2 := float64(h) * float64(a2) / 200000
	dx1 := float64(w) * 73490 / 200000
	cx := float64(x) + float64(w)/2
	cy := float64(y) + float64(h)/2
	y2, y3 := cy-dy2, cy+dy2
	x1, x2 := cx-dx1, cx+dx1
	return presetOutlineOf(
		presetRectContour(x1, y2-dy1, x2, y2),
		presetRectContour(x1, y3, x2, y3+dy1),
	)
}

// presetLightningBoltOutline draws the lightningBolt preset, whose
// definition is fixed in a 21600x21600 space.
func presetLightningBoltOutline(x, y, w, h int, adj map[string]int) presetOutline {
	const space = 21600.0
	norm := [][2]float64{
		{8472, 0}, {12860, 6080}, {11050, 6797}, {16577, 12007}, {14767, 12877},
		{21600, 21600}, {10012, 14915}, {12222, 13987}, {5022, 9705}, {7602, 8382},
		{0, 3890},
	}
	pts := make([]fpoint, 0, len(norm))
	for _, p := range norm {
		pts = append(pts, fpoint{
			float64(x) + p[0]/space*float64(w),
			float64(y) + p[1]/space*float64(h),
		})
	}
	return presetOutlineOf(pts)
}

// presetFlowChartDecisionOutline draws the flowChartDecision preset: a
// diamond, the decision branch of a flowchart.
func presetFlowChartDecisionOutline(x, y, w, h int, adj map[string]int) presetOutline {
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	return presetOutlineOf([]fpoint{
		{fx, fy + fh/2},
		{fx + fw/2, fy},
		{fx + fw, fy + fh/2},
		{fx + fw/2, fy + fh},
	})
}

// presetFrameOutline draws the frame preset: a rectangle with a rectangle cut
// out of it, the wall's width set by adj1.
func presetFrameOutline(x, y, w, h int, adj map[string]int) presetOutline {
	ss := minInt(w, h)
	if ss <= 0 {
		return presetOutlineOf()
	}
	a1 := presetClamp(presetAdjValue(adj, "adj1", 12500), 0, 50000)
	wall := float64(ss) * float64(a1) / 100000
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	return presetOutlineOf(
		presetRectContour(fx, fy, fx+fw, fy+fh),
		presetRectContour(fx+wall, fy+wall, fx+fw-wall, fy+fh-wall),
	)
}

// presetFoldedCornerOutline draws the foldedCorner preset: a rectangle whose
// bottom-right corner is folded over, the fold darkened.
func presetFoldedCornerOutline(x, y, w, h int, adj map[string]int) presetOutline {
	ss := minInt(w, h)
	if ss <= 0 {
		return presetOutlineOf()
	}
	a := presetClamp(presetAdjValue(adj, "adj", 16667), 0, 50000)
	dy2 := float64(ss) * float64(a) / 100000
	dy1 := dy2 / 5
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	x1 := fx + fw - dy2
	x2 := x1 + dy1
	y2 := fy + fh - dy2
	y1 := y2 + dy1
	body := []fpoint{
		{fx, fy},
		{fx + fw, fy},
		{fx + fw, y2},
		{x1, fy + fh},
		{fx, fy + fh},
	}
	fold := []fpoint{{x1, fy + fh}, {x2, y1}, {fx + fw, y2}}
	return presetOutline{parts: []presetPart{
		{contours: [][]fpoint{body}, shade: 1, stroke: true},
		{contours: [][]fpoint{fold}, shade: presetShadeDarkenLess, stroke: true},
	}}
}

// presetBevelOutline draws the bevel preset: a raised panel, its four edge
// bands shaded lighter on the top and the left, darker on the bottom and the
// right.
func presetBevelOutline(x, y, w, h int, adj map[string]int) presetOutline {
	ss := minInt(w, h)
	if ss <= 0 {
		return presetOutlineOf()
	}
	a := presetClamp(presetAdjValue(adj, "adj", 12500), 0, 50000)
	band := float64(ss) * float64(a) / 100000
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	x2 := fx + fw - band
	y2 := fy + fh - band
	face := presetRectContour(fx+band, fy+band, x2, y2)
	top := []fpoint{{fx, fy}, {fx + fw, fy}, {x2, fy + band}, {fx + band, fy + band}}
	bottom := []fpoint{{fx, fy + fh}, {fx + band, y2}, {x2, y2}, {fx + fw, fy + fh}}
	left := []fpoint{{fx, fy}, {fx + band, fy + band}, {fx + band, y2}, {fx, fy + fh}}
	right := []fpoint{{fx + fw, fy}, {fx + fw, fy + fh}, {x2, y2}, {x2, fy + band}}
	outer := presetRectContour(fx, fy, fx+fw, fy+fh)
	diagonals := [][]fpoint{
		{{fx, fy}, {fx + band, fy + band}},
		{{fx, fy + fh}, {fx + band, y2}},
		{{fx + fw, fy}, {x2, fy + band}},
		{{fx + fw, fy + fh}, {x2, y2}},
	}
	return presetOutline{parts: []presetPart{
		{contours: [][]fpoint{face}, shade: 1, stroke: false},
		{contours: [][]fpoint{top}, shade: presetShadeLightenLess, stroke: false},
		{contours: [][]fpoint{bottom}, shade: presetShadeDarkenLess, stroke: false},
		{contours: [][]fpoint{left}, shade: presetShadeLighten, stroke: false},
		{contours: [][]fpoint{right}, shade: presetShadeDarken, stroke: false},
		{contours: append([][]fpoint{outer, face}, diagonals...), shade: 0, stroke: true},
	}}
}

// presetCubeOutline draws the cube preset: a square front face with a top
// and a right face, each shaded.
func presetCubeOutline(x, y, w, h int, adj map[string]int) presetOutline {
	ss := minInt(w, h)
	if ss <= 0 {
		return presetOutlineOf()
	}
	a := presetClamp(presetAdjValue(adj, "adj", 25000), 0, 100000)
	depth := float64(ss) * float64(a) / 100000
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	x4 := fx + fw - depth
	y4 := fy + fh - depth
	front := []fpoint{{fx, fy + depth}, {x4, fy + depth}, {x4, fy + fh}, {fx, fy + fh}}
	right := []fpoint{{x4, fy + depth}, {fx + fw, fy}, {fx + fw, y4}, {x4, fy + fh}}
	top := []fpoint{{fx, fy + depth}, {fx + depth, fy}, {fx + fw, fy}, {x4, fy + depth}}
	outline := [][]fpoint{
		{{fx, fy + depth}, {fx + depth, fy}, {fx + fw, fy}, {fx + fw, y4}, {x4, fy + fh}, {fx, fy + fh}},
		{{fx, fy + depth}, {x4, fy + depth}},
		{{x4, fy + depth}, {x4, fy + fh}},
	}
	return presetOutline{parts: []presetPart{
		{contours: [][]fpoint{front}, shade: 1, stroke: false},
		{contours: [][]fpoint{right}, shade: presetShadeDarkenLess, stroke: false},
		{contours: [][]fpoint{top}, shade: presetShadeLightenLess, stroke: false},
		{contours: outline, shade: 0, stroke: true},
	}}
}

// presetPlaqueOutline draws the plaque preset: a rectangle whose four
// corners curve inward, each arc centred on the corner of the bounding box.
func presetPlaqueOutline(x, y, w, h int, adj map[string]int) presetOutline {
	ss := minInt(w, h)
	if ss <= 0 {
		return presetOutlineOf()
	}
	a := presetClamp(presetAdjValue(adj, "adj", 16667), 0, 50000)
	r := float64(ss) * float64(a) / 100000
	fx, fy := float64(x), float64(y)
	fw, fh := float64(w), float64(h)
	const steps = 16
	pts := []fpoint{{fx, fy + r}}
	pts = append(pts, presetArcPoints(fx, fy, r, r, 5400000, -5400000, steps)...)
	pts = append(pts, fpoint{fx + fw - r, fy})
	pts = append(pts, presetArcPoints(fx+fw, fy, r, r, 10800000, -5400000, steps)...)
	pts = append(pts, fpoint{fx + fw, fy + fh - r})
	pts = append(pts, presetArcPoints(fx+fw, fy+fh, r, r, 16200000, -5400000, steps)...)
	pts = append(pts, fpoint{fx + r, fy + fh})
	pts = append(pts, presetArcPoints(fx, fy+fh, r, r, 0, -5400000, steps)...)
	return presetOutlineOf(pts)
}

// presetStarOutline draws one of the many-pointed stars. The definition
// gives them a horizontal factor — how far the points reach sideways — and an
// adjustment that sets how deep the valleys between the points cut in. The
// points start at the top and run clockwise.
func presetStarOutline(points int, x, y, w, h int, adj map[string]int) presetOutline {
	defAdj, hf := 37500, 100000
	if points == 10 {
		// The ten-point star is the one preset that stretches sideways.
		defAdj, hf = 42533, 105146
	}
	a := presetClamp(presetAdjValue(adj, "adj", defAdj), 0, 50000)
	rx := float64(w) / 2 * float64(hf) / 100000
	ry := float64(h) / 2
	cx := float64(x) + float64(w)/2
	cy := float64(y) + float64(h)/2
	ratio := float64(a) / 50000
	step := 360.0 / float64(points)
	pts := make([]fpoint, 0, points*2)
	for k := 0; k < points; k++ {
		outer := 90 - step*float64(k)
		pts = append(pts, presetStarPoint(cx, cy, rx, ry, outer))
		pts = append(pts, presetStarPoint(cx, cy, rx*ratio, ry*ratio, outer-step/2))
	}
	return presetOutlineOf(pts)
}

// presetStarPoint returns the point of an ellipse at the given angle, which
// is measured counterclockwise from the positive x axis with the y axis
// pointing up.
func presetStarPoint(cx, cy, rx, ry, deg float64) fpoint {
	rad := deg * math.Pi / 180
	return fpoint{cx + rx*math.Cos(rad), cy - ry*math.Sin(rad)}
}
