package gopresentation

import (
	"archive/zip"
	"fmt"
	"io"
	"os"
	"strings"
	"testing"
)

func TestProbeModelR162(t *testing.T) {
	deck := os.Getenv("GOPPT_PROBE")
	if deck == "" {
		t.Skip("GOPPT_PROBE not set")
	}
	zr, err := zip.OpenReader(deck)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, f := range zr.File {
		if !strings.Contains(f.Name, "diagrams/data") || !strings.HasSuffix(f.Name, ".xml") {
			continue
		}
		rc, _ := f.Open()
		data, _ := io.ReadAll(rc)
		rc.Close()
		pts, loType, loCat, colorful, _ := parseSmartArtPoints(data)
		m, err := parseSmartArtModel(data)
		if err != nil {
			t.Fatal(err)
		}
		fmt.Println(f.Name, "loType:", loType, "loCat:", loCat, "colorful:", colorful, "pts:", len(pts))
		fmt.Println("Algo:", m.Algo, "Vert:", m.Vert, "CardList:", m.CardList, "BulletCols:", m.BulletCols, "VertBoxes:", m.VertBoxes, "Process:", m.Process)
		var walk func(n *SmartArtNode, d int)
		walk = func(n *SmartArtNode, d int) {
			fmt.Println(strings.Repeat("  ", d), fmt.Sprintf("%q kids=%d", n.Text, len(n.Children)))
			for _, c := range n.Children {
				walk(c, d+1)
			}
		}
		walk(m.Root, 0)
	}
}
