package gopresentation

import (
	"bytes"
	"image/color"
	"testing"
)

// A gradient-filled roundRect must keep the preset's corner radius: the
// gradient used to be painted over the shape's whole bounding box, so every
// gradient panel in a deck came out with four hard corners while Office
// draws it round.
//
// The discriminator is the corner point the solid-fill test uses — 7px from
// the left edge and 5px from the top one. Inside the old box fill it carries
// the gradient; inside the rounded silhouette it is slide background.

func TestGradientRoundedRectKeepsItsCorners(t *testing.T) {
	shape := `
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="RR"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="400000" y="400000"/><a:ext cx="4000000" cy="3000000"/></a:xfrm>
    <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom>
    <a:gradFill rotWithShape="1">
      <a:gsLst>
        <a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>
        <a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>
      </a:gsLst>
      <a:lin ang="0" scaled="1"/>
    </a:gradFill>
  </p:spPr>
  <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
</p:sp>`
	parts := zipParts(t, writeToBytes(t, New()))
	parts["ppt/slides/slide1.xml"] = []byte(bodyPrSlide(shape))
	pkg := buildZip(t, parts)
	pres, err := (&PPTXReader{}).ReadFromReader(bytes.NewReader(pkg), int64(len(pkg)))
	if err != nil {
		t.Fatalf("read package: %v", err)
	}
	opts := DefaultRenderOptions()
	opts.Width = 800
	opts.FontCache = NewFontCache()
	img, err := pres.SlideToImage(0, opts)
	if err != nil {
		t.Fatalf("render: %v", err)
	}
	rect := emuRect(t, pres, 400000, 400000, 4000000, 3000000, opts.Width)
	at := func(x, y int) color.RGBA {
		r, g, b, a := img.At(x, y).RGBA()
		return color.RGBA{uint8(r >> 8), uint8(g >> 8), uint8(b >> 8), uint8(a >> 8)}
	}
	bg := at(2, 2)
	cx := rect.Min.X + 7
	cy := rect.Min.Y + 5
	corner := at(cx, cy)
	if absDiff(int(corner.R), int(bg.R)) > 8 || absDiff(int(corner.G), int(bg.G)) > 8 || absDiff(int(corner.B), int(bg.B)) > 8 {
		t.Fatalf("gradient corner (%d,%d) = rgb(%d,%d,%d), bg = rgb(%d,%d,%d): the gradient ignored the corner radius",
			cx, cy, corner.R, corner.G, corner.B, bg.R, bg.G, bg.B)
	}
	centre := at(rect.Min.X+rect.Dx()/2, rect.Min.Y+rect.Dy()/2)
	if centre.R < 40 || centre.B < 40 {
		t.Fatalf("gradient centre = rgb(%d,%d,%d), want a gradient colour", centre.R, centre.G, centre.B)
	}
	top := at(rect.Min.X+rect.Dx()/2, rect.Min.Y+3)
	if absDiff(int(top.R), int(bg.R)) <= 8 && absDiff(int(top.B), int(bg.B)) <= 8 {
		t.Fatalf("gradient top edge = rgb(%d,%d,%d), want the gradient, not the background", top.R, top.G, top.B)
	}
}
