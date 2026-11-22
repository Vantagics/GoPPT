package gopresentation

import (
	"archive/zip"
	"fmt"
	"os"
	"testing"
)

// TestPatternBrushDump parses the META_DIBCREATEPATTERNBRUSH records of the
// 45541 OLE preview WMF and prints each pattern's DIB header + bits, so the
// brush pattern decoder can be built against the real layout.
func TestPatternBrushDump(t *testing.T) {
	zr, err := zip.OpenReader(`F:/pptx_corpus/web/45541_Footer.pptx`)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	var data []byte
	for _, f := range zr.File {
		if f.Name == "ppt/media/image2.wmf" {
			rc, _ := f.Open()
			data = make([]byte, f.UncompressedSize64)
			total := 0
			for total < len(data) {
				n, err := rc.Read(data[total:])
				if err != nil {
					break
				}
				total += n
			}
			rc.Close()
		}
	}
	if data == nil {
		t.Fatal("wmf not found")
	}
	pos := 18
	count := 0
	for pos+6 < len(data) {
		size := uint32(data[pos]) | uint32(data[pos+1])<<8 | uint32(data[pos+2])<<16 | uint32(data[pos+3])<<24
		fn := uint16(data[pos+4]) | uint16(data[pos+5])<<8
		rb := int(size) * 2
		if rb < 6 || pos+rb > len(data) {
			break
		}
		if fn == 0x0142 {
			count++
			body := data[pos+6 : pos+rb]
			fmt.Printf("PATTERN #%d len=%d raw=% x\n", count, len(body), body[:minInt(len(body), 64)])
		}
		pos += rb
	}
	fmt.Println("total patterns:", count)
	_ = os.Getenv
}
