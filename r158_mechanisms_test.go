package gopresentation

import (
	"bytes"
	"image"
	"image/color"
	"strings"
	"testing"
)

// r158 regression tests: the two mechanisms the 45541 trio exposed (master
// <p:bgPr><a:gradFill> backgrounds and presentation.xml <p:defaultTextStyle>
// for non-placeholder text) and the two SmartArt engine families (pyramid1,
// hProcess9) the new corpus decks exercised.

// gradBgPackage swaps the default master for one whose <p:bg> carries the
// given body — the 45541 shape: a linear gradient whose stops are scheme
// colours remapped by the master's clrMap and transformed with shade/gamma.
func gradBgPackage(t *testing.T, bgBody string) []byte {
	t.Helper()
	parts := zipParts(t, writeToBytes(t, New()))
	master := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>` + bgBody + `<p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
  </p:spTree></p:cSld>
  <p:clrMap bg1="dk2" tx1="lt1" bg2="dk1" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst/>
</p:sldMaster>`
	parts["ppt/slideMasters/slideMaster1.xml"] = []byte(master)
	return buildZip(t, parts)
}

func countColor(img image.Image, match func(color.RGBA) bool) int {
	n := 0
	b := img.Bounds()
	for y := b.Min.Y; y < b.Max.Y; y++ {
		for x := b.Min.X; x < b.Max.X; x++ {
			if match(img.At(x, y).(color.RGBA)) {
				n++
			}
		}
	}
	return n
}

// TestMasterGradBackgroundInheritsToSlide covers the master background
// gradient: a bgPr gradFill with clrMap-remapped schemeClr stops used to fall
// out of parseLayoutBackground (only solid/blip/bgRef were handled) and the
// whole deck rendered white. The stop colours here are bg1 (→ dk2 by the
// master's clrMap) shaded 46% at the far end, with the gamma/invGamma pair
// around it — the 45541 master's exact recipe.
func TestMasterGradBackgroundInheritsToSlide(t *testing.T) {
	pkg := gradBgPackage(t,
		`<p:bg><p:bgPr><a:gradFill rotWithShape="0"><a:gsLst>`+
			`<a:gs pos="0"><a:schemeClr val="bg1"/></a:gs>`+
			`<a:gs pos="100000"><a:schemeClr val="bg1"><a:gamma/><a:shade val="46275"/><a:invGamma/></a:schemeClr></a:gs>`+
			`</a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`)
	pres, err := (&PPTXReader{}).ReadFromReader(bytes.NewReader(pkg), int64(len(pkg)))
	if err != nil {
		t.Fatalf("read the package: %v", err)
	}
	// The theme's dk2 (the clrMap sends bg1 there) is #44546A in the default
	// Office theme; shade 46% multiplies the channels to about #1F2530.
	if pres.masterBackground == nil {
		t.Fatal("master background not parsed: bgPr gradFill fell out of the reader")
	}
	imgs, err := pres.SlidesToImages(goldenOptions(NewFontCache()))
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	img := imgs[0]
	w := img.Bounds().Dx()
	// top row: the unmapped end (dk2 as-is); bottom row: the shaded end
	top := img.At(w/2, 2).(color.RGBA)
	bot := img.At(w/2, img.Bounds().Dy()-3).(color.RGBA)
	if !isBlueish(top, 0x44, 0x54, 0x6A) {
		t.Fatalf("top of the gradient is %v, want the theme dk2 #44546A", top)
	}
	if !isBlueish(bot, 0x1F, 0x26, 0x30) {
		t.Fatalf("bottom of the gradient is %v, want dk2 shaded 46%% (~#1F2630)", bot)
	}
}

func isBlueish(c color.RGBA, r, g, b uint8) bool {
	// 8/8/6 tolerance per channel: the gradient resampler's rounding
	const tol = 8
	return r158AbsDiff(int(c.R), int(r)) <= tol && r158AbsDiff(int(c.G), int(g)) <= tol && r158AbsDiff(int(c.B), int(b)) <= tol
}

func r158AbsDiff(a, b int) int {
	if a > b {
		return a - b
	}
	return b - a
}

// TestDefaultTextStyleStylesNonPlaceholders covers the outermost rung: a
// plain (non-placeholder) text box inherits presentation.xml's
// <p:defaultTextStyle> — algn="ctr" here — where it declares nothing.
func TestDefaultTextStyleStylesNonPlaceholders(t *testing.T) {
	parts := zipParts(t, writeToBytes(t, New()))
	pres := parts["ppt/presentation.xml"]
	// a centred, 40pt, red default level 1
	patched := strings.Replace(string(pres),
		"</p:presentation>",
		`<p:defaultTextStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4000"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:latin typeface="Consolas"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle></p:presentation>`,
		1)
	if patched == string(pres) {
		t.Fatal("could not patch presentation.xml")
	}
	parts["ppt/presentation.xml"] = []byte(patched)
	// a plain text box on the slide — no placeholder, no paragraph
	// properties, no run properties beyond lang
	slide := string(parts["ppt/slides/slide1.xml"])
	plain := `<p:sp><p:nvSpPr><p:cNvPr id="9" name="plain"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
		`<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
		`<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>default rung</a:t></a:r></a:p></p:txBody></p:sp>`
	marker := "</p:spTree>"
	idx := strings.Index(slide, marker)
	if idx < 0 {
		t.Fatal("slide1 spTree not found")
	}
	slide = slide[:idx] + plain + slide[idx:]
	parts["ppt/slides/slide1.xml"] = []byte(slide)

	reader, err := (&PPTXReader{}).ReadFromReader(bytes.NewReader(buildZip(t, parts)), int64(len(buildZip(t, parts))))
	if err != nil {
		t.Fatalf("read: %v", err)
	}
	s := reader.GetAllSlides()[0]
	var plainShape *RichTextShape
	for _, sh := range s.shapes {
		if rt, ok := sh.(*RichTextShape); ok && rt.GetName() == "plain" {
			plainShape = rt
		}
	}
	if plainShape == nil {
		t.Fatal("plain text shape missing from the parsed slide")
	}
	p := plainShape.paragraphs[0]
	if p.alignment == nil || p.alignment.Horizontal != HorizontalCenter {
		t.Fatalf("paragraph alignment = %+v, want ctr from defaultTextStyle", p.alignment)
	}
	run, ok := p.elements[0].(*TextRun)
	if !ok || run.font == nil || run.font.Size != 40 {
		t.Fatalf("run font = %+v, want size 40 from defaultTextStyle", p.elements[0])
	}
	if run.font.Color.ARGB != "FFC00000" {
		t.Fatalf("run colour = %v, want C00000 from defaultTextStyle", run.font.Color)
	}
}

// smartArtModelFor builds a one-slide deck whose only shape is a SmartArt
// stand-in with the given model, so an engine family renders without a
// package hand-build.
func smartArtModelDeck(t *testing.T, model *SmartArtModel) *Presentation {
	t.Helper()
	pres := New()
	slide, _ := pres.GetSlide(0)
	sh := NewUnsupportedShape("diagram")
	sh.model = model
	sh.SetOffsetX(914400).SetOffsetY(914400).SetWidth(7315200).SetHeight(5029200)
	slide.AddShape(sh)
	return pres
}

// TestSmartArtEnginePyramid covers the pyramid1 family: leaves stack as
// trapezoids under one apex with black centred labels.
func TestSmartArtEnginePyramid(t *testing.T) {
	root := &SmartArtNode{}
	for _, txt := range []string{"base", "mid", "top"} {
		root.Children = append(root.Children, &SmartArtNode{Text: txt})
	}
	pres := smartArtModelDeck(t, &SmartArtModel{Root: root, Pyramid: true, Colorful: true})
	imgs, err := pres.SlidesToImages(goldenOptions(NewFontCache()))
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	img := imgs[0]
	w, h := img.Bounds().Dx(), img.Bounds().Dy()
	// the apex sits at 8% of the frame height: above it, white; at the base
	// centre: a coloured trapezoid, not white
	if !isWhiteish(rgbaAt(img, w/2, h*16/100)) {
		t.Fatalf("pixel above the apex is %v, want white", rgbaAt(img, w/2, h*16/100))
	}
	if isWhiteish(rgbaAt(img, w/2, h*8/10)) {
		t.Fatalf("pixel inside the base level is white, want a filled trapezoid")
	}
}

// TestSmartArtEngineContBlocks covers the hProcess9 family: a light arrow
// silhouette behind dark rounded cards, white labels.
func TestSmartArtEngineContBlocks(t *testing.T) {
	root := &SmartArtNode{}
	for _, txt := range []string{"A", "B", "C"} {
		root.Children = append(root.Children, &SmartArtNode{Text: txt})
	}
	pres := smartArtModelDeck(t, &SmartArtModel{Root: root, ContBlocks: true, AccentARGB: "FF4F81BD"})
	imgs, err := pres.SlidesToImages(goldenOptions(NewFontCache()))
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	img := imgs[0]
	w, h := img.Bounds().Dx(), img.Bounds().Dy()
	// the body bar's tint band above the cards (26%..31% of the frame)
	sample := rgbaAt(img, w/2, h*34/100)
	if sample.A == 0 || isWhiteish(sample) {
		t.Fatalf("body-bar pixel is %v, want the light accent tint", sample)
	}
	// a card interior is the accent, not the tint
	card := rgbaAt(img, w/4, h*52/100)
	if isWhiteish(card) {
		t.Fatalf("card interior is white, want the accent fill")
	}
	if card.R == sample.R && card.G == sample.G && card.B == sample.B {
		t.Fatalf("card fill equals the tint; the accent layer is missing")
	}
}

func rgbaAt(img image.Image, x, y int) color.RGBA {
	c := img.At(x, y).(color.RGBA)
	return c
}

func isWhiteish(c color.RGBA) bool {
	return c.A == 255 && c.R > 246 && c.G > 246 && c.B > 246
}

// TestCustomGeomEvenOddSubpathHoles covers the multi-subpath fill rule: a
// custGeom whose <a:path> holds several closed contours fills them together
// under the even-odd rule, so an inner contour becomes a hole (the
// slide-sections deck's digit bites) instead of an overlap.
func TestCustomGeomEvenOddSubpathHoles(t *testing.T) {
	pres := New()
	slide, _ := pres.GetSlide(0)
	sh := NewRichTextShape()
	sh.SetOffsetX(914400).SetOffsetY(914400).SetWidth(3657600).SetHeight(3657600)
	sh.SetFill(NewFill().SetSolid(Color{ARGB: "FFE06610"}))
	// outer 1000x1000 square, inner 400x400 square centred: the centre must
	// stay unfilled (hole), the ring filled. One point per lnTo — the
	// OOXML grammar.
	cp := &CustomGeomPath{Width: 1000, Height: 1000}
	square := func(x0, y0, side int64) []PathPoint {
		return []PathPoint{
			{X: x0, Y: y0}, {X: x0 + side, Y: y0}, {X: x0 + side, Y: y0 + side}, {X: x0, Y: y0 + side},
		}
	}
	outer, inner := square(0, 0, 1000), square(300, 300, 400)
	cp.Commands = []PathCommand{
		{Type: "moveTo", Pts: outer[:1]},
		{Type: "lnTo", Pts: outer[1:2]},
		{Type: "lnTo", Pts: outer[2:3]},
		{Type: "lnTo", Pts: outer[3:4]},
		{Type: "close"},
		{Type: "moveTo", Pts: inner[:1]},
		{Type: "lnTo", Pts: inner[1:2]},
		{Type: "lnTo", Pts: inner[2:3]},
		{Type: "lnTo", Pts: inner[3:4]},
		{Type: "close"},
	}
	sh.SetCustomPath(cp)
	slide.AddShape(sh)

	imgs, err := pres.SlidesToImages(goldenOptions(NewFontCache()))
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	img := imgs[0]
	filled := func(x, y int) bool { return !isWhiteish(rgbaAt(img, x, y)) }
	// frame: 914400..4572000 EMU of the default slide; the pixel scales come
	// from the rendered image against the slide's own EMU canvas.
	px := func(emu int64) int { return int(float64(emu) / float64(pres.layout.CX) * float64(img.Bounds().Dx())) }
	py := func(emu int64) int { return int(float64(emu) / float64(pres.layout.CY) * float64(img.Bounds().Dy())) }
	ringX, ringY := px(914400+3657600*88/1000), py(914400+3657600*10/1000)
	holeX, holeY := px(914400+3657600*500/1000), py(914400+3657600*500/1000)
	if !filled(ringX, ringY) {
		// diagnostics: where did the fill land, if anywhere?
		found := 0
		for yy := 0; yy < img.Bounds().Dy(); yy += 4 {
			for xx := 0; xx < img.Bounds().Dx(); xx += 4 {
				if filled(xx, yy) {
					found++
					if found <= 5 {
						t.Logf("filled pixel at (%d,%d) = %v", xx, yy, rgbaAt(img, xx, yy))
					}
				}
			}
		}
		t.Fatalf("ring pixel (%d,%d) is unfilled; the outer contour is missing (filled samples: %d)", ringX, ringY, found)
	}
	if filled(holeX, holeY) {
		t.Fatalf("hole pixel (%d,%d) is filled; the inner contour did not punch a hole", holeX, holeY)
	}
}
