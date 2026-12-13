package gopresentation

import (
	"bytes"
	"image/color"
	"testing"
)

// A roundRect's corner arc must be anti-aliased. The corner used to be
// decided by a binary inside/outside test, so the quarter circle was drawn
// as a staircase of whole pixels and a rounded card read as jagged. The
// draft render keeps its no-antialiasing contract.

func TestRoundRectCornerIsAntiAliased(t *testing.T) {
	shape := `
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="RR"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="400000" y="400000"/><a:ext cx="4000000" cy="3000000"/></a:xfrm>
    <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom>
    <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>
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
	blended := func(t *testing.T, draft bool) int {
		t.Helper()
		opts := DefaultRenderOptions()
		opts.Width = 800
		opts.Draft = draft
		opts.FontCache = NewFontCache()
		img, err := pres.SlideToImage(0, opts)
		if err != nil {
			t.Fatalf("render (draft=%v): %v", draft, err)
		}
		rect := emuRect(t, pres, 400000, 400000, 4000000, 3000000, opts.Width)
		at := func(x, y int) color.RGBA {
			r, g, b, a := img.At(x, y).RGBA()
			return color.RGBA{uint8(r >> 8), uint8(g >> 8), uint8(b >> 8), uint8(a >> 8)}
		}
		bg := at(2, 2)
		radius := minInt(rect.Dx(), rect.Dy()) * 10000 / 100000
		count := 0
		for py := rect.Min.Y; py < rect.Min.Y+radius; py++ {
			for px := rect.Min.X; px < rect.Min.X+radius; px++ {
				c := at(px, py)
				if c == bg {
					continue
				}
				if c.R == 255 && c.G == 0 && c.B == 0 {
					continue
				}
				count++
			}
		}
		return count
	}
	full := blended(t, false)
	if full < 8 {
		t.Fatalf("full render has %d anti-aliased corner pixels, want the corner arc to be a smooth curve", full)
	}
	draft := blended(t, true)
	if draft != 0 {
		t.Fatalf("draft render has %d anti-aliased corner pixels; a draft render skips anti-aliasing", draft)
	}
}
