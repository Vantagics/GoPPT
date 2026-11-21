package gopresentation

import (
	"regexp"
	"bytes"
	"encoding/xml"
	"errors"
	"sort"
	"strconv"
	"strings"
)

// A SmartArt data model, read from a diagram's data part when the package
// carries no cached drawing: the tree of content points with their texts and
// the layout family the deck named (the root point's loTypeId, checked
// against the layout part's own <dgm:alg>).
//
// Implementing the full layout engine — constraint solving over the layout
// definition's rule tree — is out of scope. What v1 carries is the geometry
// family (lin, snake, cycle, hier) plus per-node fills cycled over the theme
// accents, which turns the "Unsupported: SmartArt diagram" gap into a
// recognisable diagram for the LibreOffice-authored decks whose packages
// never cache a drawing.
type SmartArtModel struct {
	// Algo is the layout family: "lin", "snake", "cycle" or "hier".
	Algo string
	// BgColor is the diagram's own background colour from <dgm:bg> — the
	// coloured cross/panel behind the node shapes. Empty means no bg.
	BgColor string
	// Root's children are the content nodes hanging off the doc point.
	Root *SmartArtNode
	// Colorful marks the deck's quick style as per-node accent cycling
	// (csCatId "colorful"): each node takes the next palette slot, and list
	// diagrams paint a coloured header band over a pale body. Without it the
	// quick style is uniform — every node wears one accent — which is what
	// the LibreOffice-authored sample decks' Office exports show.
	Colorful bool
	// Process marks loCatId "process": each node renders as a coloured
	// header band over a pale body (the accent-process look), regardless of
	// the quick style's colour cycling.
	Process bool
	// Vert marks loCatId "list": the linear children flow top-to-bottom
	// (the vertical list look), not the default left-to-right.
	Vert bool
	// CardList marks loTypeId "hList*" (the horizontal list family): cards
	// sit side by side with generous gutters inside vertical margins —
	// measured off the fill-color-list Office export.
	CardList bool
	// AccentARGB carries the deck theme's resolved accent1 for the uniform
	// quick styles (csCatId "accent1"), which wear the theme colour rather
	// than the engine palette's default.
	AccentARGB string
	// BulletCols marks loTypeId "pList*" (the vertical bullet list
	// family): the parents sit side by side as tall rounded cards, each
	// holding its label over a bulleted child list, with the family's
	// decorative container band (a tinted strip carrying one empty box
	// per column) above — measured off the autofit-sync Office export.
	BulletCols bool
	// RTLSnake marks a snake layout whose live branch carries grDir="tR":
	// the grid fills right to left (the rightoleftblockdiagram deck).
	RTLSnake bool
	// VertBoxes marks loTypeId "list1" (the vertical box list): each node
	// draws as a full-width thin-outlined white box with a solid rounded
	// card overlapping its upper-left — the linear-rule-vert look,
	// measured off that deck's Office export.
	VertBoxes bool
	// ProcessTwoBox marks loTypeId "process*" (the accent-process family):
	// each node draws as a header box (blue, top-left) with a body box
	// (pale, larger, bottom-right, overlapping) — the office layout.
	ProcessTwoBox bool
	// ContBlocks marks loTypeId "hProcess9" (the continuous block process):
	// one light full-arrow silhouette behind N dark rounded cards carrying
	// the labels — the continuous-block-process deck's look, measured off
	// its Office export.
	ContBlocks bool
	// StripRows marks loTypeId "PictureStrips": stacked white bordered
	// rects with black labels and the family's black strip glyph carrying
	// the row number at each rect's left — the picture-strip deck's look,
	// measured off its Office export.
	StripRows bool
	// ParentCards marks loTypeId "bList2" (the snake-rows bullet list):
	// white rounded cards in a snake grid, each carrying its child label as
	// a black bullet line at the top and the parent label on a grey footer
	// band with the family's pale circle at the band's right end — the
	// snake-rows deck's look, measured off its Office export.
	ParentCards bool
	// MultiDir marks loTypeId "cycle7" (the multidirectional cycle): nodes
	// as rounded cards on a ring with straight double-headed arrows between
	// adjacent neighbours — the multidirectional deck's look, measured off
	// its Office export.
	MultiDir bool
	// CenterHub marks loTypeId "radial3" (the diverging radial cycle): one
	// big hub circle carrying its own label, satellites overlapping its rim
	// — the center-cycle deck's look, measured off its Office export.
	CenterHub bool
	// Pyramid marks loTypeId "pyramid1" (the basic pyramid): stacked
	// trapezoids under one apex, each level's label in black centred
	// inside its band — pyramid1 decks, measured off their Office exports.
	Pyramid bool
}

// SmartArtNode is one content point of the model.
type SmartArtNode struct {
	Text     string
	Children []*SmartArtNode
	// Asst marks a point whose dgm:type is "asst": the org-chart assistant
	// hangs left of the trunk at half depth instead of taking a leaf column
	// in the children row.
	Asst bool
}

// smartartPoint is one <dgm:pt> of the data part as parsed.
type smartartPoint struct {
	id   string
	typ  string // "", "node", "doc", "asst", and the transit/pres kinds
	text string
}

var errSmartArtNoModel = errors.New("smartart: no usable data model")

// parseSmartArtModel reads a data part into a SmartArtModel. An error means
// no usable tree was found and the caller keeps its stand-in.
// parseSmartArtBgColor extracts the diagram's own background colour from
// <dgm:bg><a:solidFill><a:srgbClr val="…"/> — the coloured cross/panel
// behind the node shapes (the background-drawingml-fallback deck's green).
// parseSmartArtBgSpec extracts the diagram background's raw colour spec from
// <dgm:bg>: an srgbClr value, or a schemeClr name with its transform children
// (the BulletTimeline deck's cream panel is schemeClr accent4 at lumMod 20% /
// lumOff 80%, which only resolves against the theme table the caller holds).
func parseSmartArtBgSpec(data []byte) (srgb, scheme string, ops []themeColorOp) {
	i := bytes.Index(data, []byte("<dgm:bg>"))
	if i < 0 {
		return "", "", nil
	}
	j := bytes.Index(data[i:], []byte("</dgm:bg>"))
	if j < 0 {
		return "", "", nil
	}
	seg := data[i : i+j]
	if m := bgColorRe.FindSubmatch(seg); m != nil {
		return strings.ToUpper(string(m[1])), "", nil
	}
	m := bgSchemeRe.FindSubmatch(seg)
	if m == nil {
		return "", "", nil
	}
	scheme = string(m[1])
	for _, om := range bgOpRe.FindAllSubmatch(seg, -1) {
		if v, err := strconv.ParseFloat(string(om[2]), 64); err == nil {
			ops = append(ops, themeColorOp{op: string(om[1]), val: v / 100000.0})
		}
	}
	return "", scheme, ops
}

// resolveSmartArtBgSpec turns a parsed background spec into an ARGB string.
func resolveSmartArtBgSpec(pres *Presentation, srgb, scheme string, ops []themeColorOp) string {
	if srgb != "" {
		return "FF" + srgb
	}
	if scheme == "" {
		return ""
	}
	argb := ""
	if pres != nil && pres.themeColors != nil {
		argb = pres.themeColors[scheme]
	}
	if argb == "" {
		if scheme == "bg1" {
			argb = "FFFFFFFF"
		} else {
			return ""
		}
	}
	return string(applyColorOps(NewColor(argb), ops).ARGB)
}

var bgColorRe = regexp.MustCompile(`srgbClr val="([0-9A-Fa-f]{6})"`)

var bgSchemeRe = regexp.MustCompile(`schemeClr val="([a-zA-Z0-9]+)"`)

var bgOpRe = regexp.MustCompile(`(lumMod|lumOff|tint|shade|satMod|alpha) val="([0-9]+)"`)

func parseSmartArtModel(data []byte) (*SmartArtModel, error) {
	pts, loType, loCat, colorful, err := parseSmartArtPoints(data)
	if err != nil {
		return nil, err
	}
	cxns, err := parseSmartArtConnections(data)
	if err != nil {
		return nil, err
	}
	model, err := buildSmartArtModel(pts, cxns, loType)
	if err != nil {
		return nil, err
	}
	if srgb, _, _ := parseSmartArtBgSpec(data); srgb != "" {
		model.BgColor = "FF" + srgb
	}
	model.Colorful = colorful
	model.Process = strings.Contains(loCat, "process")
	model.ProcessTwoBox = strings.HasPrefix(loType, "process")
	model.ContBlocks = strings.HasPrefix(loType, "hProcess9")
	model.CenterHub = strings.HasPrefix(loType, "radial3")
	model.MultiDir = strings.HasPrefix(loType, "cycle7")
	model.ParentCards = strings.HasPrefix(loType, "bList2")
	model.StripRows = strings.HasPrefix(loType, "PictureStrips")
	model.Pyramid = strings.HasPrefix(loType, "pyramid1")
	// hList1 is the horizontal bullet list: its cards flow left to right
	// (fill-color-list's three side-by-side header+body cards), so it must
	// not take the vertical list route even though its loCatId is "list".
	// The other hList variants (hList2/3 = vertical box list, the
	// table-list deck) stay vertical.
	model.CardList = strings.Contains(loType, "hList1")
	model.BulletCols = strings.HasPrefix(loType, "pList")
	model.VertBoxes = strings.Contains(loType, "list1")
	model.Vert = strings.Contains(loCat, "list") && !model.CardList && !model.BulletCols && !model.VertBoxes
	return model, nil
}

// parseSmartArtPoints collects the points and the doc point's loTypeId.
//
// The text capture walks with a parent-name stack because two elements
// share the local name "t": the point's <dgm:t> text body and each run's
// <a:t> inside it. Opening an <a:t> reset the collector, so a node whose
// body held several runs kept only the last one — the font-size deck's
// three boxes all grew the same "Automatically shrunk text".
func parseSmartArtPoints(data []byte) ([]smartartPoint, string, string, bool, error) {
	var (
		pts           []smartartPoint
		cur           smartartPoint
		inPt          bool
		inT           bool
		textParts     []string
		loType        string
		loCat         string
		modelColorful bool
		stack         []string // open-element chain, top = last
	)
	push := func(name string) { stack = append(stack, name) }
	pop := func() string {
		top := stack[len(stack)-1]
		stack = stack[:len(stack)-1]
		return top
	}
	top := func() string {
		if len(stack) == 0 {
			return ""
		}
		return stack[len(stack)-1]
	}
	decoder := xml.NewDecoder(bytes.NewReader(data))
	for {
		token, err := decoder.Token()
		if err != nil {
			break
		}
		switch t := token.(type) {
		case xml.StartElement:
			name := t.Name.Local
			switch name {
			case "pt":
				inPt = true
				cur = smartartPoint{}
				textParts = nil
				for _, attr := range t.Attr {
					switch attr.Name.Local {
					case "modelId":
						cur.id = attr.Value
					case "type":
						cur.typ = attr.Value
					}
				}
			case "prSet":
				if inPt && cur.typ == "doc" {
					for _, attr := range t.Attr {
						switch attr.Name.Local {
						case "loTypeId":
							if i := strings.LastIndex(attr.Value, "layout/"); i >= 0 {
								loType = attr.Value[i+len("layout/"):]
							}
						case "loCatId":
							loCat = attr.Value
						case "csCatId":
							// The colourful quick style cycles the accents per
							// node; every other family paints them uniformly.
							if strings.HasPrefix(attr.Value, "colorful") {
								modelColorful = true
							}
						}
					}
				}
			case "t":
				if inPt && !inT {
					parent := top()
					if parent == "pt" || strings.HasSuffix(parent, "parentOf") || parent == "" {
						// the point's own dgm:t — the outer "t"
						inT = true
						textParts = nil
					}
				}
			}
			if inT && (name == "p" || name == "br") {
				// a paragraph break or <a:br/> inside the point's text body is a line
				// break: "Max size" and "(65 pt)" run across two paragraphs
				// and Office draws them on two lines.
				if len(textParts) > 0 && !strings.HasSuffix(strings.Join(textParts, ""), "\n") {
					textParts = append(textParts, "\n")
				}
			}
			push(name)
		case xml.CharData:
			if inT && top() == "t" {
				textParts = append(textParts, string(t))
			}
		case xml.EndElement:
			name := pop()
			switch name {
			case "pt":
				if inPt {
					cur.text = strings.TrimSpace(strings.Join(textParts, ""))
					pts = append(pts, cur)
					inPt = false
				}
			case "t":
				// the point's own text-body element closes; run-level a:t
				// closings keep the collection alive
				if inT && top() == "pt" {
					inT = false
				}
			}
		}
	}
	if len(pts) == 0 {
		return nil, "", "", false, errSmartArtNoModel
	}
	return pts, loType, loCat, modelColorful, nil
}

// parseSmartArtConnections collects the parent-child links: an omitted type
// means "parOf" per ECMA-376; presentation and transition links carry
// explicit types and are skipped.
func parseSmartArtConnections(data []byte) ([][3]string, error) {
	var cxns [][3]string
	decoder := xml.NewDecoder(bytes.NewReader(data))
	attrs := map[string]string{}
	inCxn := false
	for {
		token, err := decoder.Token()
		if err != nil {
			break
		}
		switch t := token.(type) {
		case xml.StartElement:
			if t.Name.Local == "cxn" {
				inCxn = true
				attrs = map[string]string{}
				for _, attr := range t.Attr {
					attrs[attr.Name.Local] = attr.Value
				}
			}
		case xml.EndElement:
			if t.Name.Local == "cxn" && inCxn {
				typ := attrs["type"]
				if typ == "" || typ == "parOf" {
					cxns = append(cxns, [3]string{attrs["srcId"], attrs["destId"], attrs["srcOrd"]})
				}
				inCxn = false
			}
		}
	}
	return cxns, nil
}

// buildSmartArtModel assembles the tree from points and links.
func buildSmartArtModel(pts []smartartPoint, cxns [][3]string, loType string) (*SmartArtModel, error) {
	byID := make(map[string]int, len(pts))
	for i, p := range pts {
		byID[p.id] = i
	}
	var docID string
	for _, p := range pts {
		if p.typ == "doc" {
			docID = p.id
			break
		}
	}
	if docID == "" {
		return nil, errSmartArtNoModel
	}
	var childLists = map[string][]struct {
		id  string
		ord int
	}{}
	for _, cx := range cxns {
		if _, ok := byID[cx[0]]; !ok {
			continue
		}
		ord, _ := strconv.Atoi(cx[2])
		childLists[cx[0]] = append(childLists[cx[0]], struct {
			id  string
			ord int
		}{cx[1], ord})
	}
	for id := range childLists {
		list := childLists[id]
		sort.SliceStable(list, func(i, j int) bool { return list[i].ord < list[j].ord })
		childLists[id] = list
	}
	// Transition points (parTrans between a parent and its child junctions,
	// sibTrans along the sibling chain) are connectors, not content: move
	// every link that targets one up to the transition's own children, then
	// forget the transition. Without the pass-through the font-size deck's
	// "smaller" and "Automatically shrunk text" nodes hang off a parTrans
	// and fell out of the tree entirely.
	isTransit := map[string]bool{}
	parentsOf := map[string][]string{}
	for _, p := range pts {
		if p.typ == "parTrans" || p.typ == "sibTrans" {
			isTransit[p.id] = true
		}
	}
	for _, cx := range cxns {
		parentsOf[cx[1]] = append(parentsOf[cx[1]], cx[0])
	}
	for T := range isTransit {
		// lift through transit chains transit→transit→node too: resolve the
		// deepest transit's children first by walking the parent chains.
		liftTransit(T, isTransit, parentsOf, childLists)
	}
	// remove transit points from every remaining list (a second look can
	// leave one behind when two chains shared a head)
	for id := range childLists {
		kept := childLists[id][:0]
		for _, k := range childLists[id] {
			if !isTransit[k.id] {
				kept = append(kept, k)
			}
		}
		childLists[id] = kept
	}

	var build func(id string) *SmartArtNode
	build = func(id string) *SmartArtNode {
		idx, ok := byID[id]
		if !ok {
			return nil
		}
		p := pts[idx]
		if p.typ == "parTrans" || p.typ == "sibTrans" || p.typ == "pres" {
			return nil
		}
		n := &SmartArtNode{Text: p.text, Asst: p.typ == "asst"}
		for _, e := range childLists[id] {
			if child := build(e.id); child != nil {
				n.Children = append(n.Children, child)
			}
		}
		return n
	}
	var roots []*SmartArtNode
	for _, e := range childLists[docID] {
		if n := build(e.id); n != nil {
			roots = append(roots, n)
		}
	}
	// A group node that carries neither text nor kept children renders as an
	// empty box; drop it so spacer points LibreOffice emits stay invisible.
	var prune func(n *SmartArtNode) bool
	prune = func(n *SmartArtNode) bool {
		kept := n.Children[:0]
		for _, c := range n.Children {
			if prune(c) {
				kept = append(kept, c)
			}
		}
		n.Children = kept
		return n.Text != "" || len(n.Children) > 0
	}
	filtered := roots[:0]
	for _, r := range roots {
		if prune(r) {
			filtered = append(filtered, r)
		}
	}
	if len(filtered) == 0 {
		return nil, errSmartArtNoModel
	}
	m := &SmartArtModel{Algo: smartArtFamily(loType), Root: &SmartArtNode{Children: filtered}}
	return m, nil
}

// smartArtFamily maps the deck's declared layout family to one of the four
// geometry families the v1 engine lays out.
func smartArtFamily(loType string) string {
	switch {
	case strings.Contains(loType, "cycle"),
		strings.Contains(loType, "arrow"),
		strings.Contains(loType, "radial"),
		strings.Contains(loType, "circle"):
		return "cycle"
	case strings.Contains(loType, "orgChart"),
		strings.Contains(loType, "hier"),
		strings.Contains(loType, "tree"):
		return "hier"
	case strings.Contains(loType, "hList"),
		strings.Contains(loType, "list"),
		strings.Contains(loType, "lin"):
		return "lin"
	default:
		return "snake"
	}
}

// liftTransit raises the transit point's children to its parents, resolving
// transit→transit chains depth-first, then forgets the transit itself.
func liftTransit(T string, isTransit map[string]bool, parentsOf map[string][]string,
	childLists map[string][]struct {
		id  string
		ord int
	}) {
	kids := childLists[T]
	// children that are themselves transits lift first
	for _, k := range kids {
		if isTransit[k.id] {
			liftTransit(k.id, isTransit, parentsOf, childLists)
		}
	}
	// re-read the list: lifting a transit child may have rewritten it
	kids = childLists[T]
	for _, k := range kids {
		if isTransit[k.id] {
			continue
		}
		for _, P := range parentsOf[T] {
			if isTransit[P] {
				continue
			}
			childLists[P] = append(childLists[P], struct {
				id  string
				ord int
			}{k.id, k.ord})
		}
	}
	delete(childLists, T)
}
