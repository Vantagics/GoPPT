package gopresentation

import (
	"fmt"
	"image"
	"image/color"
	"math"
	"os"
	"sort"
	"strings"

	"golang.org/x/image/font"
	"golang.org/x/image/math/fixed"
)

// smartArtWrap breaks a label into lines no wider than maxW measured at face.
func smartArtWrap(text string, face font.Face, maxW int) []string {
	text = strings.TrimSpace(text)
	if text == "" {
		return nil
	}
	// A paragraph break inside the point's text body is a hard line break:
	// each paragraph wraps on its own.
	var lines []string
	for _, para := range strings.Split(text, "\n") {
		lines = append(lines, wrapOneParagraph(para, face, maxW)...)
	}
	return lines
}

func wrapOneParagraph(text string, face font.Face, maxW int) []string {
	text = strings.TrimSpace(text)
	if text == "" {
		return nil
	}
	words := strings.Fields(text)
	if len(words) == 0 {
		return nil
	}
	var lines []string
	line := words[0]
	for _, w := range words[1:] {
		cand := line + " " + w
		if font.MeasureString(face, cand).Ceil() > maxW && line != "" {
			lines = append(lines, line)
			line = w
		} else {
			line = cand
		}
	}
	lines = append(lines, line)
	return lines
}

// smartArtFitFace shrinks the label's face until the wrapped lines fit the
// box height; the corpus's Office exports big labels on big boxes — the
// "Max size (65 pt)" box — at whatever size the autofit allows.
func (r *renderer) smartArtFitFace(text string, maxW, maxH int) (font.Face, []string) {
	for size := 36; size >= 8; size -= 3 {
		f := NewFont()
		f.Size = size
		face := r.getFace(f)
		lines := smartArtWrap(text, face, maxW)
		if len(lines) == 0 {
			return face, nil
		}
		m := face.Metrics()
		th := (m.Ascent + m.Descent).Ceil()
		if len(lines)*th <= maxH {
			return face, lines
		}
	}
	f := NewFont()
	f.Size = 8
	return r.getFace(f), smartArtWrap(text, r.getFace(f), maxW)
}

// smartArtDrawLines paints wrapped label lines, each centred in its slot.
func (r *renderer) smartArtDrawLines(lines []string, face font.Face, c color.RGBA, rect image.Rectangle) {
	if len(lines) == 0 || rect.Dy() < 4 {
		return
	}
	m := face.Metrics()
	th := (m.Ascent + m.Descent).Ceil()
	total := th * len(lines)
	y := rect.Min.Y + (rect.Dy()-total)/2 + m.Ascent.Ceil()
	for _, line := range lines {
		tw := font.MeasureString(face, line).Ceil()
		cx := rect.Min.X + (rect.Dx()-tw)/2
		d := &font.Drawer{Dst: r.img, Src: image.NewUniform(drawSrc(c)), Face: face, Dot: fixed.P(cx, y)}
		d.DrawString(line)
		y += th
	}
}

// The v1 SmartArt layout engine: it lays a SmartArtModel's tree out in one of
// four geometry families and paints each node with a theme-accent fill and
// centred white text. Geometry follows the family the model declared:
//
//	lin    — children side by side across the frame, full height
//	snake  — nodes in a grid, two per row while more than two siblings
//	cycle  — nodes on a ring, as ellipses
//	hier   — levels of the tree stacked top-down, parents centred over
//	         their children's span, with a connector dropped down
//
// It is not the layout definition's constraint solver, and the reader says
// so honestly; it replaces a stark stand-in box with a diagram that reads
// like the family the deck asked for.

// renderSmartArt lays the model out inside the stand-in's frame.
func (r *renderer) renderSmartArt(model *SmartArtModel, x, y, w, h int) {
	if model == nil || model.Root == nil || len(model.Root.Children) == 0 {
		return
	}
	nodes := flattenSmartArtTop(model.Root.Children)
	face := r.getFace(NewFont())
	if model.Pyramid {
		r.smartArtPyramid(nodes, model.Colorful, face, x, y, w, h)
		return
	}
	if model.ContBlocks {
		r.smartArtContBlocks(nodes, model.Colorful, model.AccentARGB, face, x, y, w, h)
		return
	}
	if model.CenterHub {
		r.smartArtCenterHub(nodes, model.Colorful, face, x, y, w, h)
		return
	}
	if model.StripRows {
		r.smartArtStripRows(nodes, model.AccentARGB, face, x, y, w, h)
		return
	}
	if model.ParentCards {
		r.smartArtParentCards(nodes, face, x, y, w, h)
		return
	}
	if model.MultiDir {
		r.smartArtMultiDir(nodes, model.Colorful, model.AccentARGB, face, x, y, w, h)
		return
	}
	if model.Process {
		if model.ProcessTwoBox {
			r.smartArtTwoBox(nodes, model.Colorful, face, x, y, w, h)
		} else {
			r.smartArtProcessArrow(nodes, model.Colorful, face, x, y, w, h)
		}
		return
	}
	if model.BulletCols {
		r.smartArtBulletCols(nodes, model.Colorful, model.AccentARGB, face, x, y, w, h)
		return
	}
	if model.VertBoxes {
		r.smartArtVertBoxes(nodes, model.Colorful, model.AccentARGB, face, x, y, w, h)
		return
	}
	switch model.Algo {
	case "cycle":
		r.smartArtCycle(nodes, model.Colorful, model.Process, face, x, y, w, h)
	case "hier":
		r.smartArtHier(nodes, model.Colorful, model.Process, face, x, y, w, h)
	case "snake":
		r.smartArtSnake(nodes, model.Colorful, model.Process, model.RTLSnake, face, x, y, w, h)
	default:
		r.smartArtLin(nodes, model.Colorful, model.Process, model.Vert, model.CardList, face, x, y, w, h)
	}
}

// smartArtPyramid draws the pyramid1 family: N levels stacked under one apex,
// each level a trapezoid whose half-width grows linearly from the apex to the
// base (the triangle's own slope), the label in black centred inside the band.
// Measured off the pyramid1 decks' Office exports: the pyramid spans ~14%..
// 86% of the frame height, the base ~±33% of frame width around centre, and
// the levels cut the pyramid at equal heights.
func (r *renderer) smartArtPyramid(nodes []*SmartArtNode, colorful bool, face font.Face, x, y, w, h int) {
	leaves := smartArtLeaves(nodes)
	n := len(leaves)
	if n == 0 || w < 4 || h < 4 {
		return
	}
	apexY := y + h*8/100
	baseY := y + h*92/100
	cx := x + w/2
	baseHalf := w * 497 / 1000
	slope := float64(baseHalf) / float64(baseY-apexY)
	black := color.RGBA{A: 255}
	levelH := (baseY - apexY) / n
	for i, node := range leaves {
		y0 := apexY + i*levelH
		y1 := y0 + levelH
		hw0 := int(float64(y0-apexY) * slope)
		hw1 := int(float64(y1-apexY) * slope)
		// one level: a trapezoid (triangle when hw0 == 0)
		r.fillPolygon([]fpoint{
			{float64(cx - hw0), float64(y0)}, {float64(cx + hw0), float64(y0)},
			{float64(cx + hw1), float64(y1)}, {float64(cx - hw1), float64(y1)},
		}, smartArtSlot(i, colorful))
		// label: black, wrapped to the level's interior width, centred at
		// the band's vertical middle
		cy := (y0 + y1) / 2
		textW := 2 * int(float64(cy-apexY)*slope) - w*8/100
		if textW < w*12/100 {
			textW = w * 12 / 100
		}
		fitFace, lines := r.smartArtFitFace(node.Text, textW, levelH*80/100)
		r.smartArtDrawLines(lines, fitFace, black, image.Rect(cx-textW/2, y0, cx+textW/2, y1))
	}
}

// smartArtContBlocks draws the hProcess9 family: one light arrow silhouette
// (a body bar carrying a triangular head) behind N dark rounded cards, each
// with a white border and its white label. Measured off the
// continuous-block-process deck's Office export: the body bar runs
// 21%..66% of the frame at 36%..66% height, the head triangle rises from
// 57% to a tip at 85% centred on the body's middle, and the cards sit at
// 39%..65% height spread across 17%..83% of the width.
func (r *renderer) smartArtContBlocks(nodes []*SmartArtNode, colorful bool, accentARGB string, face font.Face, x, y, w, h int) {
	leaves := smartArtLeaves(nodes)
	n := len(leaves)
	if n == 0 || w < 8 || h < 8 {
		return
	}
	accent := smartArtSlot(0, false)
	if colorful {
		accent = smartArtSlot(0, true)
	}
	if accentARGB != "" {
		accent = argbToRGBA(Color{ARGB: accentARGB})
	}
	tint := color.RGBA{
		R: uint8((int(accent.R) + 255*3) / 4),
		G: uint8((int(accent.G) + 255*3) / 4),
		B: uint8((int(accent.B) + 255*3) / 4),
		A: 255,
	}
	// Office measurements sit on the canvas; the frame is 16.7%..83.3% of
	// it horizontally and 20.4%..79.6% vertically, so the canvas fractions
	// convert to frame fractions as (c-a)/b. The head's tip and bottom edge
	// land past the frame (the diagram overflows it, Office renders it
	// unclipped) — drawn anyway.
	bodyY0 := y + h*264/1000
	bodyY1 := y + h*770/1000
	bodyX0 := x + w*65/1000
	bodyX1 := x + w*785/1000
	tipX := x + w*1025/1000
	tipY := y + h*525/1000
	headTop := y + h*69/1000
	headBot := y + h*1038/1000
	cy := tipY
	// body bar
	r.fillRectFast(image.Rect(bodyX0, bodyY0, bodyX1, bodyY1), tint)
	// head triangle
	r.fillPolygon([]fpoint{
		{float64(bodyX1), float64(headTop)}, {float64(tipX), float64(cy)}, {float64(bodyX1), float64(headBot)},
	}, tint)
	// the cards, evenly spread across 17%..83% of the frame
	spanX0 := x + w*5/1000
	spanX1 := x + w*995/1000
	cardY0 := y + h*314/1000
	cardY1 := y + h*752/1000
	gap := (spanX1 - spanX0) * 6 / 100
	cardW := (spanX1 - spanX0 - gap*(n-1)) / n
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	for i, node := range leaves {
		cx0 := spanX0 + i*(cardW+gap)
		r.fillRoundedRect(cx0, cardY0, cardW, cardY1-cardY0, cardW*12/100, accent)
		// white border, one pixel wide — the Office cards carry a hairline.
		// Drawn as four inset lines: the renderer has no stroked-round-rect
		// helper and the border reads the same at this width.
		for _, ln := range [4][4]int{
			{cx0 + 1, cardY0 + 1, cx0 + cardW - 1, cardY0 + 1},
			{cx0 + 1, cardY1 - 1, cx0 + cardW - 1, cardY1 - 1},
			{cx0 + 1, cardY0 + 1, cx0 + 1, cardY1 - 1},
			{cx0 + cardW - 1, cardY0 + 1, cx0 + cardW - 1, cardY1 - 1},
		} {
			r.drawLineAA(ln[0], ln[1], ln[2], ln[3], white, 1)
		}
		fitFace, lines := r.smartArtFitFace(node.Text, cardW-cardW*16/100, cardY1-cardY0-cardY0/10)
		r.smartArtDrawLines(lines, fitFace, white, image.Rect(cx0, cardY0, cx0+cardW, cardY1))
	}
}


// smartArtCenterHub draws the radial3 family: one big hub circle carrying its
// own label with the satellites overlapping its rim. Measured off the
// center-cycle deck's Office export: the hub reads ~52% of the frame's short
// side and the satellites ~26%, sitting at 120-degree spacing with their
// centres just outside the hub's radius so each overlaps the rim; the
// intersections darken like the same hue stacked twice, which the renderer
// reproduces by drawing the satellites semi-transparent over the hub.
func (r *renderer) smartArtCenterHub(nodes []*SmartArtNode, colorful bool, face font.Face, x, y, w, h int) {
	if len(nodes) == 0 || w < 8 || h < 8 {
		return
	}
	hub, kids := nodes[0], nodes[0].Children
	short := minInt(w, h)
	// Office measurements on the square 3:2 frame: the hub reads 61% of
	// the frame wide with its centre at 64% of the frame height (the
	// diagram rides high, leaving the top arc for the first satellite),
	// the satellites 30% of the frame, their centres on a 0.335-frame
	// ring about the hub centre.
	hubD := int(float64(short) * 0.61)
	satD := int(float64(short) * 0.30)
	hubCX := x + w/2
	hubCY := y + int(float64(h)*0.64)
	ringR := float64(short) * 0.335
	slot := smartArtSlot(0, colorful)
	hubFill := smartArtBodyMix(slot, 0.45)
	r.fillEllipseAA(hubCX-hubD/2, hubCY-hubD/2, hubD, hubD, hubFill)
	// satellites: the 3-node triangle uses the measured positions — top
	// centre (0.5, 0.205 frame) and the bottom pair at 0.716/0.275 x,
	// 0.804 y — deeper than a 120-degree ring would put them; general n
	// falls back to the even ring.
	kids = kidsOf(kids)
	for i, kid := range kids {
		var ncx, ncy float64
		if len(kids) == 3 {
			switch i {
			case 0:
				ncx, ncy = 0.5, 0.205
			case 1:
				ncx, ncy = 0.716, 0.804
			default:
				ncx, ncy = 0.275, 0.804
			}
		} else {
			angle := -math.Pi/2 + 2*math.Pi*float64(i)/float64(maxInt(1, len(kids)))
			ncx = 0.5 + ringR/float64(w)*math.Cos(angle)
			ncy = 0.64 + ringR/float64(h)*math.Sin(angle)
		}
		ncxPx := x + int(ncx*float64(w))
		ncyPx := y + int(ncy*float64(h))
		fc := hubFill
		fc.A = 200
		r.fillEllipseAA(ncxPx-satD/2, ncyPx-satD/2, satD, satD, fc)
		r.drawEllipseAA(ncxPx-satD/2, ncyPx-satD/2, satD, satD, color.RGBA{R: 255, G: 255, B: 255, A: 255}, 2)
		fitFace, lines := r.smartArtFitFace(kid.Text, int(float64(satD)*0.7), int(float64(satD)*0.55))
		r.smartArtDrawLines(lines, fitFace, color.RGBA{A: 255}, image.Rect(ncxPx-satD/2, ncyPx-satD/2, ncxPx+satD/2, ncyPx+satD/2))
	}
	// hub label last, so satellites that overlap text stay beneath it
	fitFace, lines := r.smartArtFitFace(hub.Text, int(float64(hubD)*0.62), int(float64(hubD)*0.30))
	r.smartArtDrawLines(lines, fitFace, color.RGBA{A: 255}, image.Rect(hubCX-hubD/2, hubCY-hubD/2, hubCX+hubD/2, hubCY+hubD/2))
}

// kidsOf flattens the hub's child list, unwrapping a single empty wrapper
// the data model may carry between the hub and its satellites.
func kidsOf(kids []*SmartArtNode) []*SmartArtNode {
	if len(kids) == 1 && kids[0].Text == "" && len(kids[0].Children) > 0 {
		return kids[0].Children
	}
	return kids
}


// smartArtMultiDir draws the cycle7 family: rounded cards on a ring of
// 120-degree-spaced positions with straight double-headed arrows joining
// adjacent neighbours. Measured off the multidirectional deck's Office
// export: each card reads ~34% of the frame width by ~22% of its height,
// its centre sitting 29% of the frame width out from centre; the arrows
// run between card centres trimmed to the card edges, in the light mix
// the family's arrow style wears.
func (r *renderer) smartArtMultiDir(nodes []*SmartArtNode, colorful bool, accentARGB string, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 8 || h < 8 {
		return
	}
	cardW := w * 34 / 100
	cardH := h * 248 / 1000
	// the ring is an ellipse: 28.5% of the frame width horizontally, 36.2%
	// of the frame height vertically (the Office export's card centres)
	ringRX := float64(w) * 0.285
	ringRY := float64(h) * 0.362
	accent := smartArtSlot(0, colorful)
	if accentARGB != "" {
		accent = argbToRGBA(Color{ARGB: accentARGB})
	}
	arrow := smartArtBodyMix(accent, 0.45)
	centres := make([]image.Point, n)
	for i := 0; i < n; i++ {
		var px, py float64
		if n == 3 {
			// the Office triangle is not an even 3-gon: the bottom cards sit
			// lower than 120-degree spacing puts them (measured: top card
			// centre at 49% of the frame width, 12% of its height; bottom
			// cards at 21%/78% and 78%/85%)
			switch i {
			case 0:
				px, py = 0.492, 0.123
			case 1:
				px, py = 0.777, 0.847
			default:
				px, py = 0.207, 0.847
			}
		} else {
			angle := -math.Pi/2 + 2*math.Pi*float64(i)/float64(n)
			px = 0.5 + ringRX/float64(w)*math.Cos(angle)
			py = 0.5 + ringRY/float64(h)*math.Sin(angle)
		}
		centres[i] = image.Point{
			x + int(math.Round(px*float64(w))),
			y + int(math.Round(py*float64(h))),
		}
	}
	// double-headed straight arrows between adjacent cards
	aw := maxInt(3, w*9/1600)
	for i := 0; i < n; i++ {
		j := (i + 1) % n
		ax0, ay0 := float64(centres[i].X), float64(centres[i].Y)
		ax1, ay1 := float64(centres[j].X), float64(centres[j].Y)
		dx, dy := ax1-ax0, ay1-ay0
		ln := math.Sqrt(dx*dx + dy*dy)
		if ln < 1 {
			continue
		}
		ux, uy := dx/ln, dy/ln
		trim := float64(cardW) * 0.62
		x0, y0 := ax0+ux*trim, ay0+uy*trim
		x1, y1 := ax1-ux*trim, ay1-uy*trim
		r.drawLineAA(int(x0), int(y0), int(x1), int(y1), arrow, aw)
		heads := [][4]float64{{x0, y0, ux, uy}, {x1, y1, -ux, -uy}}
		for _, hd := range heads {
			hx, hy := hd[0], hd[1]
			dxu, dyu := hd[2], hd[3]
			hLen := float64(aw) * 3.6
			hW := float64(aw) * 2.6
			// head base perpendicular
			px, py := -dyu, dxu
			tip := [2]float64{hx - dxu*hLen, hy - dyu*hLen}
			l := [2]float64{hx + px*hW/2, hy + py*hW/2}
			rr := [2]float64{hx - px*hW/2, hy - py*hW/2}
			r.fillPolygon([]fpoint{{hx, hy}, {tip[0], tip[1]}, {l[0], l[1]}}, arrow)
			r.fillPolygon([]fpoint{{hx, hy}, {tip[0], tip[1]}, {rr[0], rr[1]}}, arrow)
		}
	}
	// cards on top of the arrows
	for i, node := range nodes {
		c0 := centres[i]
		r.fillRoundedRect(c0.X-cardW/2, c0.Y-cardH/2, cardW, cardH, cardW*10/100, accent)
		fitFace, lines := r.smartArtFitFace(node.Text, cardW-cardW*14/100, cardH*76/100)
		r.smartArtDrawLines(lines, fitFace, color.RGBA{A: 255}, image.Rect(c0.X-cardW/2, c0.Y-cardH/2, c0.X+cardW/2, c0.Y+cardH/2))
	}
}


// smartArtParentCards draws the bList2 family: white rounded cards in a snake
// grid, each carrying its child label as a black bullet line at the top and
// the parent label on a grey footer band, with the family's pale circle at
// the band's right end. Measured off the snake-rows deck's Office export:
// three columns of ~17%-wide cards (3% gutters) filling left to right, two
// rows for six nodes, and a footer band ~24% of the card height.
func (r *renderer) smartArtParentCards(nodes []*SmartArtNode, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 8 || h < 8 {
		return
	}
	if os.Getenv("GOPPT_DEBUG_CARDS") != "" {
		fmt.Fprintf(os.Stderr, "parentcards x=%d y=%d w=%d h=%d n=%d\n", x, y, w, h, n)
	}
	cols := (n + 1) / 2
	if cols > 4 {
		cols = 4
	}
	// Office measurements on this 16:9 deck (1600x900 export): cards 0.1531
	// canvas wide at 0.0257 gutters starting 0.2375 canvas — the frame spans
	// 0.6746 of the slide width, so in frame terms the cards read 22.7%
	// wide with a 3.8% gutter from 11.1%; two rows pitched 53.3% of the
	// frame height, card 45% tall, footer band 29.7% of it.
	cardW := w * 227 / 1000
	gutterX := w * 38 / 1000
	cardH := h * 45 / 100
	gutterY := h * 83 / 1000
	gridX0 := x + w*111/1000
	gridY0 := y - h*16/1000
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	black := color.RGBA{A: 255}
	grey := color.RGBA{R: 165, G: 165, B: 165, A: 255}
	pale := color.RGBA{R: 219, G: 219, B: 219, A: 255}
	border := color.RGBA{R: 170, G: 170, B: 170, A: 255}
	for i, node := range nodes {
		col, row := i%cols, i/cols
		cx0 := gridX0 + col*(cardW+gutterX)
		cy0 := gridY0 + row*(cardH+gutterY)
		rect := image.Rect(cx0, cy0, cx0+cardW, cy0+cardH)
		r.fillRoundedRect(rect.Min.X, rect.Min.Y, rect.Dx(), rect.Dy(), rect.Dx()*6/100, white)
		r.drawRoundedRectBorder(rect, rect.Dx()*6/100, 1, border)
		// child label: black bullet line at the top-left inset
		_, lines := r.smartArtFitFace("• "+node.Children[0].Text, rect.Dx()-rect.Dx()*12/100, rect.Dy()*30/100)
		r.smartArtDrawLines(lines, face, black, image.Rect(
			rect.Min.X+rect.Dx()*6/100, rect.Min.Y+rect.Dy()*5/100,
			rect.Max.X-rect.Dx()*6/100, rect.Min.Y+rect.Dy()*35/100))
		// grey footer band with the parent label
		bandH := rect.Dy() * 24 / 100
		band := image.Rect(rect.Min.X, rect.Max.Y-bandH, rect.Max.X, rect.Max.Y)
		r.fillRectBlend(band, grey)
		_, plines := r.smartArtFitFace(node.Text, band.Dx()-band.Dx()*30/100, band.Dy()*70/100)
		r.smartArtDrawLines(plines, face, white, image.Rect(
			band.Min.X+band.Dx()*3/100, band.Min.Y+band.Dy()*8/100,
			band.Max.X-band.Dx()*24/100, band.Max.Y-band.Dy()*8/100))
		// pale circle riding the band's right end: its centre sits on the
		// card's right edge just above the band bottom (Office: 0.391, 0.470
		// canvas against a 0.3906 card edge and 0.4944 band bottom)
		cr := band.Dy() * 110 / 100
		ccx := band.Max.X - cr/2
		ccy := band.Max.Y - cr/2 + band.Dy()*6/100
		r.fillEllipseAA(ccx-cr/2, ccy-cr/2, cr, cr, pale)
	}
}

// drawRoundedRectBorder strokes a rounded rectangle outline.
func (r *renderer) drawRoundedRectBorder(rect image.Rectangle, radius, width int, c color.RGBA) {
	x0, y0, x1, y1 := rect.Min.X, rect.Min.Y, rect.Max.X, rect.Max.Y
	r.drawLineAA(x0+radius, y0, x1-radius, y0, c, width)
	r.drawLineAA(x0+radius, y1, x1-radius, y1, c, width)
	r.drawLineAA(x0, y0+radius, x0, y1-radius, c, width)
	r.drawLineAA(x1, y0+radius, x1, y1-radius, c, width)
	r.drawLineAA(x0+radius, y0+radius, x0, y0+radius, c, width)
	r.drawLineAA(x1-radius, y0+radius, x1, y0+radius, c, width)
	r.drawLineAA(x0+radius, y1-radius, x0, y1-radius, c, width)
	r.drawLineAA(x1-radius, y1-radius, x1, y1-radius, c, width)
}


// smartArtStripRows draws the PictureStrips family: stacked white rects with
// a blue border and a big black label, each fronted by the family's black
// strip glyph — a tab shape with a diagonal cut and a thick base bar —
// carrying the row number. Measured off the picture-strip deck's Office
// export (1600x1200): rects span 0.345..0.845 canvas at 0.2877 canvas tall
// with a 0.03 gap, and the glyph occupies the rect's left 0.11 canvas.
func (r *renderer) smartArtStripRows(nodes []*SmartArtNode, accentARGB string, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 40 || h < 40 {
		return
	}
	accent := smartArtSlot(0, false)
	if accentARGB != "" {
		accent = argbToRGBA(Color{ARGB: accentARGB})
	}
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	black := color.RGBA{A: 255}
	rectH := float64(h) * 0.2877 / float64(n) * 3
	if rectH > float64(h)*0.88/float64(n) {
		rectH = float64(h) * 0.88 / float64(n)
	}
	pitch := float64(h) * 0.97 / float64(n)
	rectX := x + int(float64(w)*0.1206)
	rectW := int(float64(w) * 0.7506)
	for i, node := range nodes {
		rectY := y + int(float64(i)*pitch)
		rect := image.Rect(rectX, rectY, rectX+rectW, rectY+int(rectH))
		r.fillRectFast(rect, white)
		r.drawRectBorder(rect, argbToRGBA(Color{ARGB: hexARGB(accent)}), 2, BorderSolid)
		// the strip glyph: a white tab with black bands — the top band
		// running right, a diagonal band dropping to the right edge, the
		// solid inner-corner triangle and the thick base bar (the Office
		// glyph's four black masses)
		glyphX0 := rectX - int(float64(w)*0.001)
		glyphX1 := glyphX0 + int(float64(w)*0.165)
		glyphY0 := rectY - int(float64(h)*0.028)
		glyphY1 := rect.Max.Y + int(float64(h)*0.006)
		r.fillRectFast(image.Rect(glyphX0, glyphY0, glyphX1, glyphY1), white)
		gw := float64(glyphX1 - glyphX0)
		gh := float64(glyphY1 - glyphY0)
		cutStart := 0.36 // top band ends here; the diagonal takes over
		// top band
		r.fillPolygonAA([]fpoint{
			{float64(glyphX0), float64(glyphY0)},
			{float64(glyphX0) + gw*cutStart, float64(glyphY0)},
			{float64(glyphX0) + gw*cutStart, float64(glyphY0) + gh*0.16},
			{float64(glyphX0), float64(glyphY0) + gh*0.16},
		}, black)
		// diagonal band from the top band's end down to the right edge
		r.fillPolygonAA([]fpoint{
			{float64(glyphX0) + gw*cutStart, float64(glyphY0)},
			{float64(glyphX0) + gw*cutStart + gw*0.10, float64(glyphY0)},
			{float64(glyphX1), float64(glyphY0) + gh*0.34},
			{float64(glyphX1), float64(glyphY0) + gh*0.52},
			{float64(glyphX0) + gw*cutStart, float64(glyphY0) + gh*0.16},
		}, black)
		// solid inner-corner triangle
		r.fillPolygonAA([]fpoint{
			{float64(glyphX0) + gw*cutStart + gw*0.10, float64(glyphY0)},
			{float64(glyphX1), float64(glyphY0) + gh*0.34 - gh*0.10},
			{float64(glyphX1), float64(glyphY0) + gh*0.34},
		}, black)
		// thick base bar
		r.fillRectFast(image.Rect(glyphX0, glyphY1-int(gh*0.16), glyphX1, glyphY1), black)
		// the row number on the glyph's white pocket
		num := fmt.Sprintf("%d", i+1)
		numRect := image.Rect(glyphX0+int(gw*0.08), rectY+int(rectH)*22/100,
			glyphX1-int(gw*0.10), rectY+int(rectH)*78/100)
		nf := NewFont()
		nf.Size = int(float64(h) * 0.038)
		r.smartArtDrawLines([]string{num}, r.getFace(nf), black, numRect)
		// the label, black, vertically centred in the white rect
		fitFace, lines := r.smartArtFitFace(node.Text, int(float64(rectW)*0.5), int(float64(rectH)*0.6))
		r.smartArtDrawLines(lines, fitFace, black, image.Rect(
			rectX+int(float64(rectW)*0.16), rect.Min.Y,
			rectX+int(float64(rectW)*0.72), rect.Max.Y))
	}
}


// flattenSmartArtTop unwraps a single empty root wrapper the tree may carry.
func flattenSmartArtTop(nodes []*SmartArtNode) []*SmartArtNode {
	if len(nodes) == 1 && nodes[0].Text == "" && len(nodes[0].Children) > 0 {
		return nodes[0].Children
	}
	return nodes
}

// smartArtSlot is the palette slot for node index i. A colourful quick
// style cycles the accents per node (starting one slot in, where the
// fill-color-list deck's red/green/purple headers live); a uniform quick
// style pins every node to the first accent.
func smartArtSlot(i int, colorful bool) color.RGBA {
	palette := chartColors()
	if colorful {
		return palette[(i+1)%len(palette)]
	}
	return palette[0]
}

// smartArtBody is the tinted light fill under a node's colour band.
func smartArtBody(slot color.RGBA) color.RGBA {
	// two-tenths of the accent over eight of white: the pale body the
	// colourful quick style paints under the header band.
	return color.RGBA{
		R: uint8((int(slot.R)*2 + 255*8) / 10),
		G: uint8((int(slot.G)*2 + 255*8) / 10),
		B: uint8((int(slot.B)*2 + 255*8) / 10),
		A: 255,
	}
}

// smartArtNode paints one node box: the fill (a coloured header band over a
// pale body when the box is tall enough) and the white label centred in it.
func (r *renderer) smartArtNode(n *SmartArtNode, i int, colorful, twoToneOnly bool, face font.Face, rect image.Rectangle) {
	if rect.Dx() < 4 || rect.Dy() < 4 {
		return
	}
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	slot := smartArtSlot(i, colorful)
	twoTone := colorful || twoToneOnly
	if twoTone && rect.Dy() > 24 {
		bandH := rect.Dy() * 22 / 100
		if bandH > 46*rect.Dy()/100 {
			bandH = rect.Dy() * 46 / 100
		}
		head := image.Rect(rect.Min.X, rect.Min.Y, rect.Max.X, rect.Min.Y+bandH)
		body := image.Rect(rect.Min.X, rect.Min.Y+bandH, rect.Max.X, rect.Max.Y)
		r.fillRectFast(head, slot)
		r.fillRectFast(body, smartArtBody(slot))
		face, lines := r.smartArtFitFace(n.Text, head.Dx(), head.Dy())
		r.smartArtDrawLines(lines, face, white, head)
		return
	}
	r.fillRectFast(rect, slot)
	face, lines := r.smartArtFitFace(n.Text, rect.Dx()-8, rect.Dy()-8)
	inner := image.Rect(rect.Min.X+3, rect.Min.Y+2, rect.Max.X-3, rect.Max.Y-2)
	r.smartArtDrawLines(lines, face, white, inner)
}

// smartArtLeaves flattens a tree to its leaf nodes — the list and process
// families draw one box per content item, not per group node.
func smartArtLeaves(nodes []*SmartArtNode) []*SmartArtNode {
	var out []*SmartArtNode
	var visit func(n *SmartArtNode)
	visit = func(n *SmartArtNode) {
		if len(n.Children) == 0 {
			out = append(out, n)
			return
		}
		for _, c := range n.Children {
			visit(c)
		}
	}
	for _, n := range nodes {
		visit(n)
	}
	return out
}

// smartArtLin lays the children across the frame, each full height.
func (r *renderer) smartArtLin(nodes []*SmartArtNode, colorful, twoTone, vert, cardRow bool, face font.Face, x, y, w, h int) {
	// loCatId "list" with a hierarchy: the vert tree draws parent headers
	// over child rows — the table-list deck's Parent/Child 1/Child 2 look.
	// This check runs BEFORE leaf flattening so the hierarchy survives.
	if vert {
		hasKids := false
		for _, node := range nodes {
			if len(node.Children) > 0 {
				hasKids = true
				break
			}
		}
		if hasKids {
			r.smartArtVertTree(nodes, colorful, twoTone, face, x, y, w, h)
			return
		}
	}
	nodes = smartArtLeaves(nodes)
	n := len(nodes)
	if n == 0 || w < 1 {
		return
	}
	if vert {
		// loCatId "list" without hierarchy: nodes flow top-to-bottom, full
		// width each, with a vertical gap (the linear-rule-vert stack). A
		// single node fills its frame — the LO "default" family's lone card
		// spans ~93% of it, where a stacked list keeps 15% breathing room.
		ch := h / n
		insetPct := 15
		if n == 1 {
			insetPct = 4
		}
		for i, node := range nodes {
			rect := image.Rect(x, y+i*ch, x+w, y+(i+1)*ch)
			if i == n-1 {
				rect.Max.Y = y + h
			}
			inset := ch * insetPct / 100
			rect.Min.Y += inset
			rect.Max.Y -= inset
			r.smartArtNode(node, i, colorful, twoTone, face, rect)
		}
		return
	}
	cw := w / n
	// The colourful list lays nodes with a gutter between them — the
	// fill-color-list export keeps ~4% of each column as breathing room —
	// and the header band reads at a fifth of the column, not a third.
	gap := cw * 4 / 100
	// The hList cards float inside the frame: ~10% gutters and ~8% vertical
	// margins top and bottom (measured off the fill-color-list export).
	marginY := 0
	if cardRow {
		gap = cw * 10 / 100
		marginY = h * 8 / 100
	}
	for i, node := range nodes {
		rect := image.Rect(x+i*cw, y+marginY, x+(i+1)*cw, y+h-marginY)
		if i == n-1 {
			rect.Max.X = x + w
		}
		if gap > 0 {
			if i > 0 {
				rect.Min.X += gap / 2
			}
			if i < n-1 {
				rect.Max.X -= gap / 2
			}
		}
		r.smartArtNode(node, i, colorful, twoTone, face, rect)
	}
}

// smartArtSnake lays the children in a grid: one entry per row while there
// are two or fewer (the font-size deck's stacked boxes), otherwise two per
// row (the block-diagram wrap the rightoleft deck's export shows).
func (r *renderer) smartArtSnake(nodes []*SmartArtNode, colorful, twoTone, rtl bool, face font.Face, x, y, w, h int) {
	nodes = smartArtLeaves(nodes)
	n := len(nodes)
	if n == 0 || w < 1 || h < 1 {
		return
	}
	cols := 2
	if n <= 2 {
		cols = 1
	}
	// The RTL grid centres at ~72% of the frame width, margins and all —
	// the rightoleft export keeps ~14% of the frame free on each side.
	if rtl {
		inset := int(float64(w) * 0.14)
		x += inset
		w -= 2 * inset
	}
	rows := (n + cols - 1) / cols
	cw := w / cols
	ch := h / rows
	gx := cw * 6 / 100
	gy := ch * 12 / 100
	for i, node := range nodes {
		row := i / cols
		col := i % cols
		if rtl {
			// The grDir="tR" branch flows right to left: mirror the column.
			col = cols - 1 - col
		}
		rect := image.Rect(x+col*cw, y+row*ch, x+(col+1)*cw, y+(row+1)*ch)
		if col < cols-1 {
			rect.Max.X -= gx
		}
		if row < rows-1 {
			rect.Max.Y -= gy
		}
		if i > 0 && col > 0 {
			rect.Min.X += gx / 2
		}
		if i > 0 && row > 0 {
			rect.Min.Y += gy / 2
		}
		// centre the odd-count last row (the pre-mirror column index tells
		// whether the row started at the flow edge)
		if i == n-1 && i%cols == 0 && cols > 1 {
			centre := x + w/2
			off := centre - (rect.Min.X+rect.Max.X)/2
			rect = rect.Add(image.Pt(off, 0))
		}
		r.smartArtNode(node, i, colorful, twoTone, face, rect)
	}
}

// smartArtCycle places the children on a ring, drawn as ellipses with their
// white label centred.
func (r *renderer) smartArtCycle(nodes []*SmartArtNode, colorful, twoTone bool, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 1 || h < 1 {
		return
	}
	cx := float64(x) + float64(w)/2
	cy := float64(y) + float64(h)/2
	radius := float64(minInt(w, h)) / 2 * 0.70
	// Node size: the Office export's circles read at ~28% of the frame's
	// short side with clear gaps to their neighbours; the chord between
	// adjacent ring positions still caps the diameter so dense rings (the
	// autoTxRot deck's 12 nodes) never overlap.
	d := 2 * radius * math.Sin(math.Pi/float64(n)) * 0.78
	if d > float64(minInt(w, h))*0.28 {
		d = float64(minInt(w, h)) * 0.28
	}
	// The label scales with its circle (the export's caps read ~28% of it).
	lf := NewFont()
	lf.Size = maxInt(10, minInt(64, int(d*0.28)))
	labelFace := r.getFace(lf)
	arrowSlot := smartArtBodyMix(smartArtSlot(0, colorful), 0.45)
	for i, node := range nodes {
		angle := -math.Pi/2 + 2*math.Pi*float64(i)/float64(n)
		ncx := cx + radius*math.Cos(angle)
		ncy := cy + radius*math.Sin(angle)
		ix := int(math.Round(ncx - d/2))
		iy := int(math.Round(ncy - d/2))
		nodeRect := image.Rect(ix, iy, ix+int(d), iy+int(d))
		r.fillEllipseAA(nodeRect.Min.X, nodeRect.Min.Y, nodeRect.Dx(), nodeRect.Dy(), smartArtSlot(i, colorful))
		r.drawStringCentered(strings.ReplaceAll(node.Text, "\n", " "), labelFace, color.RGBA{R: 255, G: 255, B: 255, A: 255}, nodeRect)
	}
	// A small chevron rides the ring between each pair of neighbours,
	// pointing along the flow.
	for i := 0; i < n; i++ {
		mid := -math.Pi/2 + 2*math.Pi*(float64(i)+0.5)/float64(n)
		acx := cx + radius*math.Cos(mid)
		acy := cy + radius*math.Sin(mid)
		// tangential direction (clockwise flow)
		tx, ty := -math.Sin(mid), math.Cos(mid)
		sz := d * 0.30
		hx, hy := tx*sz/2, ty*sz/2
		nx, ny := -ty, tx
		pts := []fpoint{
			{acx + hx, acy + hy},
			{acx - hx + nx*sz*0.45, acy - hy + ny*sz*0.45},
			{acx - hx - nx*sz*0.45, acy - hy - ny*sz*0.45},
		}
		r.fillPolygon(pts, arrowSlot)
	}
}

func smartArtCountLeaves(n *SmartArtNode) int {
	if len(n.Children) == 0 {
		return 1
	}
	c := 0
	for _, ch := range n.Children {
		c += smartArtCountLeaves(ch)
	}
	return c
}

// smartArtHier draws the classic tidy org tree, the shape loTypeId
// orgChart1's Office export shows: every node gets the SAME box, leaves sit
// in equal columns side by side, a parent is centred over the span of its
// subtree's columns, and elbow connectors (down-stub, bus, down-stubs) link
// the rows. Connector lines paint first so boxes cover them.
func (r *renderer) smartArtHier(nodes []*SmartArtNode, colorful, twoTone bool, face font.Face, x, y, w, h int) {
	if len(nodes) == 0 || w < 1 || h < 1 {
		return
	}
	// The depth count adds a level for every assistant band on the deepest
	// chain: the org chart's assistant row sits between the parent and the
	// children, so the children shift one row down.
	var maxDepth func(list []*SmartArtNode) int
	maxDepth = func(list []*SmartArtNode) int {
		md := 0
		for _, node := range list {
			d := maxDepth(node.Children)
			for _, c := range node.Children {
				if c.Asst {
					d++
					break
				}
			}
			if d > md {
				md = d
			}
		}
		return md + 1
	}
	deep := maxDepth(nodes)
	colW := float64(w) / float64(totalHierLeaves(nodes))
	if colW < 1 {
		return
	}
	rowH := float64(h) / float64(deep)
	bw := int(colW * 0.92)
	if bw < 24 {
		bw = 24
	}
	// Org-chart cards keep a near-fixed width regardless of the leaf count:
	// a two-leaf parent's columns would otherwise stretch its card across
	// half the frame (the Office export's cards read at ~26% of it).
	if bw > int(float64(w)*0.30) {
		bw = int(float64(w) * 0.30)
	}
	bh := int(rowH * 0.72)
	if bh > bw*9/10 {
		bh = bw * 9 / 10
	}

	type entry struct {
		node  *SmartArtNode
		depth int
		cx    float64
		cy    float64
		leafL float64
		leafR float64
	}
	var boxes []entry
	var edges [][2]float64
	colCursor := 0.0

	// stackRows counts the rows a hanging branch's subtree consumes: each
	// descendant takes its own row, in sequence.
	var stackRows func(n *SmartArtNode) int
	stackRows = func(n *SmartArtNode) int {
		rows := 1
		for _, c := range n.Children {
			rows += stackRows(c)
		}
		return rows
	}
	// layoutHangingRow draws node's whole subtree as a vertical stack below
	// its own box: each descendant takes the next row on the same column,
	// tied to the trunk that descends node's left edge (the classic hanging
	// org chart law — org-chart2's B2/C3/C4 stack exactly this way). Returns
	// the next free row.
	var layoutHangingRow func(n *SmartArtNode, depth int, cx, colL, colR float64) int
	layoutHangingRow = func(n *SmartArtNode, depth int, cx, colL, colR float64) int {
		cy := float64(y) + (float64(depth)+0.5)*rowH
		boxes = append(boxes, entry{n, depth, cx, cy, colL, colR})
		trunkX := cx - float64(bw)/2
		nextRow := depth + 1
		if len(n.Children) > 0 {
			edges = append(edges, [2]float64{trunkX, cy + float64(bh)/2}, [2]float64{trunkX, float64(y) + (float64(nextRow)+0.5)*rowH})
		}
		for _, c := range n.Children {
			ccy := float64(y) + (float64(nextRow)+0.5)*rowH
			edges = append(edges, [2]float64{trunkX, ccy}, [2]float64{cx - float64(bw)/2, ccy})
			nextRow = layoutHangingRow(c, nextRow, cx, colL, colR)
		}
		return nextRow
	}
	var layout func(n *SmartArtNode, depth int)
	layout = func(n *SmartArtNode, depth int) {
		if len(n.Children) == 0 {
			colX := colCursor
			colCursor += colW
			// colX is frame-relative; the box centres land in slide space,
			// so the frame's own x joins here — a frame that doesn't sit at
			// the slide origin (org-chart's graphicFrame starts a third of
			// the way in) laid its whole tree off to the left without it.
			cx := float64(x) + colX + colW/2
			cy := float64(y) + (float64(depth)+0.5)*rowH
			boxes = append(boxes, entry{n, depth, cx, cy, float64(x) + colX, float64(x) + colX + colW})
			return
		}
		// Assistants hang off the trunk in their own band between this
		// parent and the children; only the regular children take leaf
		// columns, and they shift a row down when a band exists.
		var kids, assts []*SmartArtNode
		for _, c := range n.Children {
			if c.Asst {
				assts = append(assts, c)
			} else {
				kids = append(kids, c)
			}
		}
		kidDepth := depth + 1
		if len(assts) > 0 {
			kidDepth = depth + 2
		}
		var kidCx []float64
		var kidCy []float64
		firstL, lastR := 0.0, 0.0
		for i, c := range kids {
			if i == len(kids)-1 && len(c.Children) > 0 {
				// The hanging branch: the last child's whole subtree stacks
				// vertically below its box on one column (Office's hanging
				// org chart — org-chart2's B2/C3/C4).
				colX := colCursor
				colCursor += colW
				hcx := float64(x) + colX + colW/2
				hl, hr := float64(x)+colX, float64(x)+colX+colW
				idx := len(boxes)
				layoutHangingRow(c, kidDepth, hcx, hl, hr)
				ch := boxes[idx]
				kidCx = append(kidCx, ch.cx)
				kidCy = append(kidCy, ch.cy)
				if i == 0 {
					firstL = ch.leafL
				}
				lastR = ch.leafR
				continue
			}
			layout(c, kidDepth)
			ch := boxes[len(boxes)-1]
			kidCx = append(kidCx, ch.cx)
			kidCy = append(kidCy, float64(y)+(float64(kidDepth)+0.5)*rowH)
			if i == 0 {
				firstL = ch.leafL
			}
			lastR = ch.leafR
		}
		cx := (firstL + lastR) / 2
		cy := float64(y) + (float64(depth)+0.5)*rowH
		boxes = append(boxes, entry{n, depth, cx, cy, firstL, lastR})
		// Assistant boxes: one band row between the parent and the children
		// row, over the first child's column, with a horizontal tie to the
		// trunk (multiple assistants stack within the band).
		for j, a := range assts {
			acy := float64(y) + (float64(depth)+1.5)*rowH + float64(j)*rowH*0.4
			acx := cx
			if len(kidCx) > 0 {
				acx = kidCx[0]
			}
			boxes = append(boxes, entry{a, kidDepth, acx, acy, firstL, firstL + colW})
			if len(assts) == 1 {
				edges = append(edges, [2]float64{acx + float64(bw)/2, acy}, [2]float64{cx, acy})
			}
		}
		// elbow pieces: parent stub down, bus across, child stubs down
		busY := float64(y) + (float64(depth)+1.0)*rowH - rowH*0.18
		parentBot := float64(y) + (float64(depth)+0.5)*rowH + float64(bh)/2
		edges = append(edges, [2]float64{cx, parentBot}, [2]float64{cx, busY})
		for i := range kidCx {
			edges = append(edges, [2]float64{cx, busY}, [2]float64{kidCx[i], busY})
			edges = append(edges, [2]float64{kidCx[i], busY}, [2]float64{kidCx[i], kidCy[i]})
		}
	}
	for _, node := range nodes {
		layout(node, 0)
	}

	grey := color.RGBA{R: 130, G: 130, B: 130, A: 255}
	for i := 0; i+1 < len(edges); i += 2 {
		r.drawLineAA(int(edges[i][0]), int(edges[i][1]), int(edges[i+1][0]), int(edges[i+1][1]), grey, 1)
	}

	sort.SliceStable(boxes, func(i, j int) bool { return boxes[i].depth < boxes[j].depth })
	for i := range boxes {
		b := boxes[i]
		cy := b.cy
		rect := image.Rect(int(b.cx)-bw/2, int(cy)-bh/2, int(b.cx)+bw/2, int(cy)+bh/2)
		if rect.Min.X < 0 {
			rect = rect.Add(image.Pt(-rect.Min.X, 0))
		}
		r.fillRectFast(rect, smartArtSlot(b.depth, colorful))
		// Fit the label like the engine's other families: wrap to the box
		// width and shrink until the lines fit the box height — the org
		// chart's two-paragraph manager card and narrow employee boxes
		// clipped their text at a fixed size.
		tf, lines := r.smartArtFitFace(b.node.Text, rect.Dx()-8, rect.Dy()-6)
		r.smartArtDrawLines(lines, tf, color.RGBA{R: 255, G: 255, B: 255, A: 255}, rect)
	}
}

// totalHierLeaves counts the leaf columns across the top-level subtrees.
// Assistant nodes hang off the trunk instead of taking a leaf column, so
// they don't count; a node's LAST child hangs into a vertical stack, which
// also takes one column however deep its subtree runs (the org-chart
// hanging layout).
func totalHierLeaves(nodes []*SmartArtNode) int {
	n := 0
	for _, node := range nodes {
		n += hierLeafCount(node)
	}
	if n == 0 {
		n = 1
	}
	return n
}

func hierLeafCount(n *SmartArtNode) int {
	if len(n.Children) == 0 {
		if n.Asst {
			return 0
		}
		return 1
	}
	sum := 0
	for i, c := range n.Children {
		if i == len(n.Children)-1 && len(c.Children) > 0 {
			// the hanging branch: one column for the whole stack
			sum += 1
			continue
		}
		sum += hierLeafCount(c)
	}
	return sum
}

// smartArtVertTree renders a parent-children hierarchy vertically: each
// parent draws as a full-width header band, its children as a horizontal
// row below (the table-list deck's Parent/Child 1/Child 2 layout).
func (r *renderer) smartArtVertTree(nodes []*SmartArtNode, colorful, twoTone bool, face font.Face, x, y, w, h int) {
	// count total rows: one per top-level node + one per child row
	rows := 0
	for _, node := range nodes {
		rows++
		if len(node.Children) > 0 {
			rows++
		}
	}
	rowH := float64(h) / float64(rows)
	curY := float64(y)
	for i, node := range nodes {
		// parent header: full width
		hdrH := int(rowH)
		hdrRect := image.Rect(x, int(curY), x+w, int(curY)+hdrH)
		r.fillRectFast(hdrRect, smartArtSlot(i, colorful))
		face2, lines := r.smartArtFitFace(node.Text, hdrRect.Dx()-16, hdrRect.Dy()-8)
		inner := image.Rect(hdrRect.Min.X+8, hdrRect.Min.Y+4, hdrRect.Max.X-8, hdrRect.Max.Y-4)
		r.smartArtDrawLines(lines, face2, color.RGBA{R: 255, G: 255, B: 255, A: 255}, inner)
		curY += float64(hdrH)
		// children row: side by side below the parent
		if len(node.Children) > 0 {
			kids := node.Children
			kw := w / len(kids)
			kidH := int(rowH)
			for j, kid := range kids {
				kidRect := image.Rect(x+j*kw, int(curY), x+(j+1)*kw, int(curY)+kidH)
				if j == len(kids)-1 {
					kidRect.Max.X = x + w
				}
				r.fillRectFast(kidRect, smartArtSlot(i, colorful))
				face3, klines := r.smartArtFitFace(kid.Text, kidRect.Dx()-16, kidRect.Dy()-8)
				kinner := image.Rect(kidRect.Min.X+8, kidRect.Min.Y+4, kidRect.Max.X-8, kidRect.Max.Y-4)
				r.smartArtDrawLines(klines, face3, color.RGBA{R: 255, G: 255, B: 255, A: 255}, kinner)
			}
			curY += float64(kidH)
		}
	}
}

// smartArtBulletCols draws the pList family (vertical bullet list): a tinted
// container band across the top carrying one empty rounded box per column,
// then the columns themselves as tall rounded cards below, each holding its
// node label over a bulleted child list. Geometry and colours are measured
// off the autofit-sync Office export: the band spans the full frame at 45%
// of its height, the boxes and cards share the column x-spans (29% of the
// frame wide with 3% gutters and 3% side insets), the cards run from the
// band's bottom edge down to the frame bottom, and the whole family wears
// one accent — the container near-white, the boxes a step darker, the cards
// the raw accent.
func (r *renderer) smartArtBulletCols(nodes []*SmartArtNode, colorful bool, accentARGB string, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 40 || h < 40 {
		return
	}
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	slot := smartArtSlot(0, colorful)
	if accentARGB != "" {
		// A uniform quick style wears the deck theme's own accent1.
		slot = argbToRGBA(Color{ARGB: accentARGB})
	}
	// The band's tint runs ~75% of the way to white; the empty boxes inside
	// sit a step darker at ~68% (measured off the autofit-sync export).
	band := smartArtBodyMix(slot, 0.75)
	boxFill := smartArtBodyMix(slot, 0.68)
	bandH := h * 45 / 100
	r.fillRoundedRect(x, y, w, bandH, h*4/100, band)
	// Column spans: 3% side insets, 3% gutters.
	inset := w * 3 / 100
	gutter := w * 3 / 100
	colW := (w - 2*inset - (n-1)*gutter) / n
	if colW < 8 {
		return
	}
	boxInset := h * 63 / 1000
	boxTop := y + boxInset
	boxH := bandH - 2*boxInset
	radius := h * 15 / 1000
	for i := range nodes {
		bx := x + inset + i*(colW+gutter)
		r.fillRoundedRect(bx, boxTop, colW, boxH, radius, boxFill)
	}
	// The cards hang right below the band and run to the frame bottom.
	cardY := y + bandH + 2
	cardH := y + h - cardY
	textX := w * 25 / 1000 // the label/bullet inset inside a card, in px
	for i, node := range nodes {
		bx := x + inset + i*(colW+gutter)
		r.fillRoundedRect(bx, cardY, colW, cardH, radius, slot)
		r.smartArtBulletText(node, face, white, bx+textX, cardY+textX, colW-2*textX, cardH-2*textX)
	}
}

// smartArtBulletText paints one card's content: the node label left-aligned
// near the top, then one bullet line per child, wrapping each to the card
// width and shrinking until every child fits (the autofit the deck is named
// for).
func (r *renderer) smartArtBulletText(node *SmartArtNode, face font.Face, c color.RGBA, tx, ty, tw, th int) {
	if tw < 20 || th < 20 {
		return
	}
	children := node.Children
	label := node.Text
	// Collect the bullet lines once per size: label first, then "• child".
	lines := func(f font.Face, lw int) []string {
		out := smartArtWrap(label, f, lw)
		for _, kid := range children {
			out = append(out, smartArtWrap("• "+kid.Text, f, lw)...)
		}
		return out
	}
	face, all := func() (font.Face, []string) {
		for size := 14; size >= 8; size -= 2 {
			f := NewFont()
			f.Size = size
			fc := r.getFace(f)
			if ls := lines(fc, tw); len(ls) > 0 {
				m := fc.Metrics()
				if len(ls)*int((m.Ascent+m.Descent).Ceil()) <= th {
					return fc, ls
				}
			}
		}
		f := NewFont()
		f.Size = 8
		return r.getFace(f), lines(r.getFace(f), tw)
	}()
	m := face.Metrics()
	thh := int((m.Ascent + m.Descent).Ceil())
	y := ty
	for _, line := range all {
		if y+thh > ty+th {
			break
		}
		d := &font.Drawer{Dst: r.img, Src: image.NewUniform(drawSrc(c)), Face: face, Dot: fixed.P(tx, y+m.Ascent.Ceil())}
		d.DrawString(line)
		y += thh
	}
}

// smartArtVertBoxes draws the list1 family (vertical box list): each row is
// a full-width thin-outlined white box with a solid rounded card overlapping
// its upper-left, the node label sitting small at the card's top-left.
// Geometry measured off the linear-rule-vert Office export (1600px wide, one
// 776px frame of three rows): the outlined box spans the whole frame at 63%
// of a row's pitch, starting 35% in; the card runs from the row top to 73%
// of the pitch at 69% of the frame width, offset 5.4% from the left; the
// card corners round at ~1.4% of the frame width.
func (r *renderer) smartArtVertBoxes(nodes []*SmartArtNode, colorful bool, accentARGB string, face font.Face, x, y, w, h int) {
	nodes = smartArtLeaves(nodes)
	n := len(nodes)
	if n == 0 || w < 40 || h < 40 {
		return
	}
	slot := smartArtSlot(0, colorful)
	if accentARGB != "" {
		slot = argbToRGBA(Color{ARGB: accentARGB})
	}
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	// A lone node (the vertical-box-list deck's single "X") centres a wide
	// card over the outlined box — Office: card 70% of the frame width from
	// 4.2%, 47% of the frame height from 16.2%, label vertically centred at
	// the card's left inset, non-italic. The multi-row ladder keeps r116.
	if n == 1 {
		obY := y + int(float64(h)*0.415)
		obH := int(float64(h) * 0.456)
		r.fillRectFast(image.Rect(x, obY, x+w, obY+obH), white)
		r.drawRectBorder(image.Rect(x, obY, x+w, obY+obH), argbToRGBA(Color{ARGB: hexARGB(slot)}), 2, BorderSolid)
		cardX := x + int(float64(w)*0.042)
		cardW := int(float64(w) * 0.70)
		cardY := y + int(float64(h)*0.162)
		cardH := int(float64(h) * 0.473)
		r.fillRoundedRect(cardX, cardY, cardW, cardH, int(float64(cardW)*0.045), slot)
		fitFace, lines := r.smartArtFitFace(nodes[0].Text, int(float64(cardW)*0.82), int(float64(cardH)*0.60))
		r.smartArtDrawLines(lines, fitFace, white, image.Rect(cardX+int(float64(cardW)*0.06), cardY, cardX+int(float64(cardW)*0.42), cardY+cardH))
		return
	}
	pitch := float64(h) / float64(n)
	outlineW := maxInt(int(float64(w)*0.003), 2)
	cardX := x + int(float64(w)*0.054)
	cardW := int(float64(w) * 0.694)
	radius := int(float64(w) * 0.014)
	// The label rides the card's top-left, sized like the export's ~11pt
	// italic on a 188px-tall card.
	lf := NewFont()
	lf.Size = 11
	lf.SetItalic(true)
	labelFace := r.getFace(lf)
	m := labelFace.Metrics()
	lh := int((m.Ascent + m.Descent).Ceil())
	for i, node := range nodes {
		rowY := float64(y) + float64(i)*pitch
		// The outlined box sits behind, lower than the card.
		obY := int(rowY + pitch*0.351)
		obH := int(pitch * 0.633)
		if obY+obH > y+h {
			obH = y + h - obY
		}
		r.fillRectFast(image.Rect(x, obY, x+w, obY+obH), white)
		r.drawRectBorder(image.Rect(x, obY, x+w, obY+obH), argbToRGBA(Color{ARGB: hexARGB(slot)}), outlineW, BorderSolid)
		// The solid card overlaps the box's top edge.
		cY := int(rowY)
		cH := int(pitch * 0.726)
		r.fillRoundedRect(cardX, cY, cardW, cH, radius, slot)
		// Label at the card's top-left.
		tx := cardX + int(float64(w)*0.025)
		ty := cY + int(float64(cH)*0.12)
		d := &font.Drawer{Dst: r.img, Src: image.NewUniform(drawSrc(white)), Face: labelFace, Dot: fixed.P(tx, ty+lh)}
		d.DrawString(node.Text)
	}
}

// hexARGB renders an RGBA back into the ARGB hex string the colour helpers
// take.
func hexARGB(c color.RGBA) string {
	return fmt.Sprintf("%02X%02X%02X%02X", c.A, c.R, c.G, c.B)
}

// smartArtBodyMix blends an accent toward white by the given weight — the
// family's container tints.
func smartArtBodyMix(slot color.RGBA, weight float64) color.RGBA {
	mix := func(v uint8) uint8 {
		return uint8(float64(v)*(1-weight) + 255*weight)
	}
	return color.RGBA{R: mix(slot.R), G: mix(slot.G), B: mix(slot.B), A: 255}
}

// smartArtProcessArrow draws the hProcess3 family's single arrow shape:
// a rect body with a triangular tip pointing right, all children's texts
// evenly spaced inside in white. The arrow fills with one accent — the
// office export for the linear-rule deck shows this arrow, not separate
// boxes per item.
func (r *renderer) smartArtProcessArrow(nodes []*SmartArtNode, colorful bool, face font.Face, x, y, w, h int) {
	if len(nodes) == 0 || w < 1 || h < 1 {
		return
	}
	slot := smartArtSlot(0, colorful)
	// The hProcess3 composite packs the arrow into the upper-middle of its
	// frame and notches the profile: the body is a low rect, the head's
	// back edge rises above the body top, and the tip lands ~72% down the
	// arrow's height (measured off the linear-rule export: the arrow spans
	// 19%..63% of the frame, body top at 18% of the arrow, head back at
	// 75% of the width, tip at the right edge, body's bottom-right corner
	// pulled in to 92.5%).
	ax, ay, aw, ah := float64(x), float64(y)+float64(h)*0.19, float64(w), float64(h)*0.44
	pts := [][2]float64{
		{ax, ay + ah*0.18},
		{ax + aw*0.754, ay + ah*0.18},
		{ax + aw*0.754, ay},
		{ax + aw, ay + ah*0.72},
		{ax + aw*0.925, ay + ah},
		{ax, ay + ah},
	}
	var fpts []fpoint
	for _, p := range pts {
		fpts = append(fpts, fpoint{p[0], p[1]})
	}
	r.fillPolygon(fpts, slot)

	// texts evenly spaced across the body (the head excluded), centred in
	// the body band
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	n := len(nodes)
	bodyW := aw * 0.754
	slotW := bodyW / float64(n)
	bodyTop := ay + ah*0.18
	bodyH := ah * 0.82
	for i, node := range nodes {
		cx := ax + slotW*(float64(i)+0.5)
		nodeRect := image.Rect(int(cx-slotW/2), int(bodyTop), int(cx+slotW/2), int(bodyTop+bodyH))
		face2, lines := r.smartArtFitFace(node.Text, nodeRect.Dx()-8, nodeRect.Dy()-6)
		inner := image.Rect(nodeRect.Min.X+4, nodeRect.Min.Y+2, nodeRect.Max.X-4, nodeRect.Max.Y-2)
		r.smartArtDrawLines(lines, face2, white, inner)
	}
}

func (r *renderer) smartArtTwoBox(nodes []*SmartArtNode, colorful bool, face font.Face, x, y, w, h int) {
	n := len(nodes)
	if n == 0 || w < 1 || h < 1 {
		return
	}
	white := color.RGBA{R: 255, G: 255, B: 255, A: 255}
	dark := color.RGBA{R: 50, G: 50, B: 50, A: 255}
	// Geometry measured off the accent-process export: each pair spans ~43%
	// of the frame with ~14% gaps, the header sits at 8%..42% of the frame
	// height at 82% of the pair width, and the white bordered body overlaps
	// it from 29% down to 85%, offset right by 18% of the pair.
	gap := float64(w) * 0.14 / float64(maxInt(n-1, 1))
	pairW := (float64(w) - gap*float64(n-1)) / float64(n)
	radius := int(float64(h) * 0.04)
	for i, node := range nodes {
		px := float64(x) + float64(i)*(pairW+gap)
		slot := smartArtSlot(i, colorful)
		hx, hw := px, pairW*0.82
		hy, hh := float64(y)+float64(h)*0.08, float64(h)*0.34
		r.fillRoundedRect(int(hx), int(hy), int(hw), int(hh), radius, slot)
		// header label: left-aligned, centred vertically
		hFace, hLines := r.smartArtFitFace(node.Text, int(hw*0.75), int(hh*0.8))
		if len(hLines) > 0 {
			m := hFace.Metrics()
			th := (m.Ascent + m.Descent).Ceil()
			tx := int(hx + pairW*0.11)
			ty := int(hy+hh/2) - th*len(hLines)/2 + m.Ascent.Ceil()
			for _, line := range hLines {
				d := &font.Drawer{Dst: r.img, Src: image.NewUniform(drawSrc(white)), Face: hFace, Dot: fixed.P(tx, ty)}
				d.DrawString(line)
				ty += th
			}
		}
		// body: white with the accent's own border, offset down-right so it
		// overlaps the header's bottom edge
		bx, bw := px+pairW*0.18, pairW*0.82
		by, bh := float64(y)+float64(h)*0.29, float64(h)*0.56
		bRect := image.Rect(int(bx), int(by), int(bx+bw), int(by+bh))
		// The body sits a touch translucent: the header shows through the
		// overlap as a pale wash (the export's overlap region is not white).
		r.fillRoundedRect(bRect.Min.X, bRect.Min.Y, bRect.Dx(), bRect.Dy(), radius, color.RGBA{R: 255, G: 255, B: 255, A: 235})
		r.drawRoundedRect(bRect.Min.X, bRect.Min.Y, bRect.Dx(), bRect.Dy(), radius, slot, 2)
		// children as bullet lines at the body's top-left
		kFace := NewFont()
		kFace.Size = maxInt(10, int(float64(h)*0.045))
		kidFace := r.getFace(kFace)
		m := kidFace.Metrics()
		th := (m.Ascent + m.Descent).Ceil()
		kx := int(bx + pairW*0.12)
		ky := int(by+float64(h)*0.04) + m.Ascent.Ceil()
		for _, kid := range node.Children {
			if ky+th > bRect.Max.Y-4 {
				break
			}
			d := &font.Drawer{Dst: r.img, Src: image.NewUniform(drawSrc(dark)), Face: kidFace, Dot: fixed.P(kx, ky)}
			d.DrawString(strings.ReplaceAll("• "+kid.Text, "\n", " "))
			ky += th
		}
		// the arrow rides the gap between pairs, at the header/body overlap
		if i < n-1 {
			agx := px + pairW + gap/2
			acy := float64(y) + float64(h)*0.42
			aw := gap * 0.8
			ahh := float64(h) * 0.045
			tailW := aw * 0.55
			mix := smartArtBodyMix(slot, 0.35)
			r.fillPolygon([]fpoint{
				{agx - aw/2, acy - ahh/2},
				{agx - aw/2 + tailW, acy - ahh/2},
				{agx - aw/2 + tailW, acy - ahh},
				{agx + aw/2, acy},
				{agx - aw/2 + tailW, acy + ahh},
				{agx - aw/2 + tailW, acy + ahh/2},
				{agx - aw/2, acy + ahh/2},
			}, mix)
		}
	}
}
