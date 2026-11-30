package gopptx

import (
	"archive/zip"
	"encoding/xml"
	"errors"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// the named wrappers the write fragments are marshaled into (the root of
// the XML the encoder writes must be a named type).
type (
	fragPP struct {
		PP *ParagraphProperties `xml:"a:pPr"`
	}
	fragRP struct {
		RP *RunProperties `xml:"a:rPr"`
	}
	fragLn struct {
		Ln *Line `xml:"a:ln"`
	}
	fragSP struct {
		SP *ShapeProperties `xml:"p:spPr"`
	}
	fragTB struct {
		TB *TextBody `xml:"p:txBody"`
	}
	fragBG struct {
		BG *bg `xml:"p:bg"`
	}
	fragNV struct {
		NV *NonVisualProperties `xml:"p:nvPr"`
	}
	fragCN struct {
		CN *CommonNonVisualProperties `xml:"p:cNvPr"`
	}
)

// fidelityFragRoundTrip unmarshals the XML fragment (an element of the slide
// part with the prefixes of the slide part) into unmarshalTo, then calls
// convert (which builds the write value with the converter of the library,
// the same converter the save path performs), marshals the write value and
// checks that the wanted substrings of the fragment survive the cycle.
func fidelityFragRoundTrip(t *testing.T, frag string, unmarshalTo interface{}, convert func() interface{}, wants ...string) {
	t.Helper()

	if err := xml.Unmarshal([]byte(frag), unmarshalTo); err != nil {
		t.Fatalf("unmarshal the fragment: %v", err)
	}
	out, err := xml.Marshal(convert())
	if err != nil {
		t.Fatalf("marshal the write type: %v", err)
	}
	s := string(out)
	for _, want := range wants {
		if !strings.Contains(s, want) {
			t.Fatalf("the part of the element is not preserved on the read-convert-write cycle:\nwant %q in:\n%s", want, s)
		}
	}
}

// textbreakTarget provides the slide and the shape of the fixture
// test/textbreak.pptx: the shape has two paragraphs, the first is the runs
// "Line one", the line break, the run "Line two", and the second is the
// paragraph with the paragraph properties (algn="r") and the slide number
// field.
func textbreakTarget(t *testing.T, f *File) (int, int) {
	t.Helper()
	for _, slide := range f.GetSlideList() {
		shapes, err := f.GetShapes(slide)
		if err != nil {
			t.Fatal(err)
		}
		for i := range shapes {
			body := shapes[i].TextBody
			if body == nil || shapes[i].NonVisualShapeProperties == nil ||
				shapes[i].NonVisualShapeProperties.CommonNonVisualProperties == nil {
				continue
			}
			for j := range body.Paragraph {
				para := &body.Paragraph[j]
				if len(para.Runs) == 2 && len(para.Breaks) == 1 &&
					para.Runs[0].Text == "Line one" && para.Runs[1].Text == "Line two" {
					return slide, shapes[i].NonVisualShapeProperties.CommonNonVisualProperties.ID
				}
			}
		}
	}
	t.Fatal("the target shape of the fixture was not found")
	return 0, 0
}

// TestSetShapeTextParagraphs checks that the text body read by
// GetShapeTextParagraphs (the paragraph properties, the text runs and the
// end paragraph run properties) can be modified and set back by
// SetShapeTextParagraphs without losing the paragraph properties: the
// alignment (algn) and the end paragraph run properties of the paragraph of
// the fixture are preserved after the round trip.
func TestSetShapeTextParagraphs(t *testing.T) {
	f, err := OpenFile(filepath.Join("test", "textbreak.pptx"))
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	slide, id := textbreakTarget(t, f)

	if _, err := f.GetShapeTextParagraphs(slide, 999); err == nil {
		t.Fatal("expected an error for the non existing shape")
	}

	paras, err := f.GetShapeTextParagraphs(slide, id)
	if err != nil {
		t.Fatal(err)
	}
	if len(paras) != 2 {
		t.Fatalf("the number of the paragraphs = %d, want 2: %+v", len(paras), paras)
	}
	// the paragraph properties and the end paragraph run properties of the
	// second paragraph are returned
	if paras[1].Properties == nil || paras[1].Properties.Align == nil ||
		*paras[1].Properties.Align != "r" {
		t.Fatalf("the paragraph properties are not returned: %+v", paras[1].Properties)
	}
	if paras[1].EndParagraphRunProperties == nil {
		t.Fatal("the end paragraph run properties are not returned")
	}
	if len(paras[1].Runs) != 1 || paras[1].Runs[0].Kind != TextRunField {
		t.Fatalf("the runs of the second paragraph are not returned: %+v", paras[1].Runs)
	}

	// append the run to the second paragraph and set the paragraphs back
	paras[1].Runs = append(paras[1].Runs, TextRun{Kind: TextRunText, Run: DecodeRuns{Text: " more"}})
	if err := f.SetShapeTextParagraphs(slide, id, paras); err != nil {
		t.Fatal(err)
	}

	out := filepath.Join(t.TempDir(), "paragraphs.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	part, _ := f.getSlideXMLPath(slide)
	slideXML := string(readZipPart(t, out, part))
	// the paragraph properties and the end paragraph run properties are
	// preserved on save
	if !strings.Contains(slideXML, `algn="r"`) {
		t.Fatalf("the paragraph properties (algn) are lost on save:\n%s", slideXML)
	}
	if !strings.Contains(slideXML, "endParaRPr") {
		t.Fatalf("the end paragraph run properties are lost on save:\n%s", slideXML)
	}
	// the run is appended after the field in the document order
	if !strings.Contains(slideXML, "</a:fld><a:r><a:t> more</a:t>") {
		t.Fatalf("the run is not appended after the field in the slide XML:\n%s", slideXML)
	}

	// the text and the paragraph properties are preserved on the next load
	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	text, err := f2.GetShapeText(slide, id)
	if err != nil {
		t.Fatal(err)
	}
	if text != "Line one\nLine two\n1 more" {
		t.Fatalf("GetShapeText = %q, want %q", text, "Line one\nLine two\n1 more")
	}
	paras2, err := f2.GetShapeTextParagraphs(slide, id)
	if err != nil {
		t.Fatal(err)
	}
	if paras2[1].Properties == nil || paras2[1].Properties.Align == nil ||
		*paras2[1].Properties.Align != "r" {
		t.Fatalf("the paragraph properties are lost after load: %+v", paras2[1].Properties)
	}
	if paras2[1].EndParagraphRunProperties == nil {
		t.Fatal("the end paragraph run properties are lost after load")
	}
	wantKinds := []TextRunKind{TextRunField, TextRunText}
	for i, run := range paras2[1].Runs {
		if run.Kind != wantKinds[i] {
			t.Fatalf("the kind of the text run %d after load = %d, want %d: %+v", i, run.Kind, wantKinds[i], paras2[1].Runs)
		}
	}
}

// TestAppendShapeTextRuns checks that AppendShapeTextRuns appends the text
// runs to the last paragraph of the shape: the paragraph properties of the
// paragraph are kept, the text body is created when the shape has no text
// body, and the empty paragraph is created when the text body has no
// paragraphs.
func TestAppendShapeTextRuns(t *testing.T) {
	f, err := OpenFile(filepath.Join("test", "textbreak.pptx"))
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	slide, id := textbreakTarget(t, f)

	if err := f.AppendShapeTextRuns(slide, 999, []TextRun{{Kind: TextRunText, Run: DecodeRuns{Text: "x"}}}); err == nil {
		t.Fatal("expected an error for the non existing shape")
	}
	if err := f.AppendShapeTextRuns(999, id, nil); err == nil {
		t.Fatal("expected an error for the non existing slide")
	}
	if err := f.AppendShapeTextRuns(slide, id, []TextRun{{Kind: TextRunKind(42)}}); !errors.Is(err, ErrTextRunKindInvalid) {
		t.Fatalf("expected ErrTextRunKindInvalid, got %v", err)
	}

	// the append keeps the text and the paragraph properties of the
	// paragraph (the paragraph of the fixture has the alignment algn="r")
	textBefore, err := f.GetShapeText(slide, id)
	if err != nil {
		t.Fatal(err)
	}
	if err := f.AppendShapeTextRuns(slide, id, []TextRun{{Kind: TextRunText, Run: DecodeRuns{Text: " +appended"}}}); err != nil {
		t.Fatal(err)
	}
	text, err := f.GetShapeText(slide, id)
	if err != nil {
		t.Fatal(err)
	}
	if text != textBefore+" +appended" {
		t.Fatalf("the appended text = %q, want %q", text, textBefore+" +appended")
	}
	out := filepath.Join(t.TempDir(), "append.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	part, _ := f.getSlideXMLPath(slide)
	slideXML := string(readZipPart(t, out, part))
	if !strings.Contains(slideXML, `algn="r"`) {
		t.Fatalf("the paragraph properties (algn) are lost by the append:\n%s", slideXML)
	}

	// the shape without the text body: the text body is created by the
	// append, the repeated appends are accumulated
	f2 := NewFile()
	defer f2.Close()
	slide2 := f2.GetSlideList()[0]
	shapeID, err := f2.CreateShape(slide2, DecodeShapeProperties{}, DecodeTextBody{})
	if err != nil {
		t.Fatal(err)
	}
	if err := f2.AppendShapeTextRuns(slide2, shapeID, []TextRun{{Kind: TextRunText, Run: DecodeRuns{Text: "A"}}}); err != nil {
		t.Fatal(err)
	}
	if err := f2.AppendShapeTextRuns(slide2, shapeID, []TextRun{{Kind: TextRunText, Run: DecodeRuns{Text: "B"}}}); err != nil {
		t.Fatal(err)
	}
	text, err = f2.GetShapeText(slide2, shapeID)
	if err != nil {
		t.Fatal(err)
	}
	if text != "AB" {
		t.Fatalf("the repeated appends = %q, want %q", text, "AB")
	}
}

// TestCreateTextbox checks that CreateTextbox creates the text box (the
// preset geometry "rect", the txBox marker) at the given position and size
// with the given text, and that the text box is preserved on save and on the
// next load.
func TestCreateTextbox(t *testing.T) {
	f := NewFile()
	defer f.Close()
	slideID := f.GetSlideList()[0]

	shapeID, err := f.CreateTextbox(slideID, 914400, 1828800, 5486400, 914400, "Hello\nWorld")
	if err != nil {
		t.Fatal(err)
	}
	if _, err := f.CreateTextbox(999, 0, 0, 0, 0, "x"); err == nil {
		t.Fatal("expected an error for the non existing slide")
	}

	text, err := f.GetShapeText(slideID, shapeID)
	if err != nil {
		t.Fatal(err)
	}
	if text != "Hello\nWorld" {
		t.Fatalf("GetShapeText = %q, want %q", text, "Hello\nWorld")
	}

	shapes, err := f.GetShapes(slideID)
	if err != nil {
		t.Fatal(err)
	}
	var box *decodeShape
	for i := range shapes {
		if shapes[i].NonVisualShapeProperties.CommonNonVisualProperties.ID == shapeID {
			box = &shapes[i]
		}
	}
	if box == nil {
		t.Fatal("the text box was not found in the slide")
	}
	if box.NonVisualShapeProperties.CommonNonVisualShapeProperties.TxBox == nil ||
		*box.NonVisualShapeProperties.CommonNonVisualShapeProperties.TxBox != true {
		t.Fatal("the text box marker (txBox) is not set")
	}
	if box.ShapeProperties.PresetGeometry == nil || box.ShapeProperties.PresetGeometry.Preset != "rect" {
		t.Fatalf("the preset geometry of the text box is not rect: %+v", box.ShapeProperties.PresetGeometry)
	}
	if box.ShapeProperties.Xfrm.Offset.X != 914400 || box.ShapeProperties.Xfrm.Offset.Y != 1828800 ||
		box.ShapeProperties.Xfrm.Extents.CX != 5486400 || box.ShapeProperties.Xfrm.Extents.CY != 914400 {
		t.Fatalf("the position and the size of the text box are not set: %+v", box.ShapeProperties.Xfrm)
	}

	out := filepath.Join(t.TempDir(), "textbox.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	slideXML := string(readZipPart(t, out, "ppt/slides/slide1.xml"))
	if !strings.Contains(slideXML, `txBox="1"`) {
		t.Fatalf("the text box marker is lost on save:\n%s", slideXML)
	}
	if !strings.Contains(slideXML, `prst="rect"`) ||
		!strings.Contains(slideXML, `x="914400"`) || !strings.Contains(slideXML, `y="1828800"`) ||
		!strings.Contains(slideXML, `cx="5486400"`) {
		t.Fatalf("the geometry of the text box is lost on save:\n%s", slideXML)
	}

	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	text2, err := f2.GetShapeText(slideID, shapeID)
	if err != nil {
		t.Fatal(err)
	}
	if text2 != "Hello\nWorld" {
		t.Fatalf("GetShapeText after load = %q, want %q", text2, "Hello\nWorld")
	}
}

// TestSetShapeLine checks that SetShapeLine sets the line (a:ln) of the
// shape, GetShapeLine returns it, DeleteShapeLine deletes it, and the line
// is preserved on save and on the next load.
func TestSetShapeLine(t *testing.T) {
	f := NewFile()
	defer f.Close()
	slideID := f.GetSlideList()[0]
	titleID := titleShapeID(t, f, slideID)

	if err := f.SetShapeLine(slideID, 999, DecodeLine{}); err == nil {
		t.Fatal("expected an error for the non existing shape")
	}
	if _, err := f.GetShapeLine(slideID, 999); err == nil {
		t.Fatal("expected an error for the non existing shape")
	}
	if err := f.DeleteShapeLine(slideID, 999); err == nil {
		t.Fatal("expected an error for the non existing shape")
	}

	width := 12700
	line := DecodeLine{
		Width:     &width,
		SolidFill: &DecodeSolidFill{SolidRGBColor: &SolidRGBColor{Val: "FF0000"}},
	}
	if err := f.SetShapeLine(slideID, titleID, line); err != nil {
		t.Fatal(err)
	}
	got, err := f.GetShapeLine(slideID, titleID)
	if err != nil {
		t.Fatal(err)
	}
	if got == nil || got.Width == nil || *got.Width != 12700 ||
		got.SolidFill == nil || got.SolidFill.SolidRGBColor == nil ||
		got.SolidFill.SolidRGBColor.Val != "FF0000" {
		t.Fatalf("GetShapeLine = %+v, want the line with the width 12700 and the color FF0000", got)
	}

	out := filepath.Join(t.TempDir(), "line.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	slideXML := string(readZipPart(t, out, "ppt/slides/slide1.xml"))
	if !strings.Contains(slideXML, `w="12700"`) || !strings.Contains(slideXML, "FF0000") {
		t.Fatalf("the line is not saved in the slide XML:\n%s", slideXML)
	}

	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	got2, err := f2.GetShapeLine(slideID, titleID)
	if err != nil {
		t.Fatal(err)
	}
	if got2 == nil || got2.Width == nil || *got2.Width != 12700 {
		t.Fatalf("the line is lost after load: %+v", got2)
	}

	if err := f2.DeleteShapeLine(slideID, titleID); err != nil {
		t.Fatal(err)
	}
	got3, err := f2.GetShapeLine(slideID, titleID)
	if err != nil {
		t.Fatal(err)
	}
	if got3 != nil {
		t.Fatalf("GetShapeLine after delete = %+v, want nil", got3)
	}
}

// TestXfrmRotFlipRoundTrip checks that the rotation (rot) and the flip
// (flipH, flipV) of the transform of the shape are preserved on save and on
// the next load.
func TestXfrmRotFlipRoundTrip(t *testing.T) {
	f := NewFile()
	defer f.Close()
	slideID := f.GetSlideList()[0]
	titleID := titleShapeID(t, f, slideID)

	shapes, err := f.GetShapes(slideID)
	if err != nil {
		t.Fatal(err)
	}
	var cur *DecodeXfrm
	for i := range shapes {
		if shapes[i].NonVisualShapeProperties.CommonNonVisualProperties.ID == titleID {
			cur = shapes[i].ShapeProperties.Xfrm
		}
	}
	if cur == nil {
		t.Fatal("the transform of the title shape was not found")
	}

	rot := 5400000
	flipH := 1
	flipV := 0
	xfrm := DecodeXfrm{Offset: cur.Offset, Extents: cur.Extents, Rot: &rot, FlipH: &flipH, FlipV: &flipV}
	if err := f.SetShapeXfrm(slideID, titleID, xfrm); err != nil {
		t.Fatal(err)
	}

	out := filepath.Join(t.TempDir(), "rot.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	slideXML := string(readZipPart(t, out, "ppt/slides/slide1.xml"))
	if !strings.Contains(slideXML, `rot="5400000"`) || !strings.Contains(slideXML, `flipH="1"`) {
		t.Fatalf("the rotation and the flip are not saved in the slide XML:\n%s", slideXML)
	}

	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	shapes2, err := f2.GetShapes(slideID)
	if err != nil {
		t.Fatal(err)
	}
	for i := range shapes2 {
		if shapes2[i].NonVisualShapeProperties.CommonNonVisualProperties.ID != titleID {
			continue
		}
		x := shapes2[i].ShapeProperties.Xfrm
		if x == nil || x.Rot == nil || *x.Rot != 5400000 || x.FlipH == nil || *x.FlipH != 1 ||
			x.FlipV == nil || *x.FlipV != 0 {
			t.Fatalf("the rotation and the flip are lost after load: %+v", x)
		}
	}
}

// withSlidePartModified provides a function to copy the pptx file with the
// given slide part modified: the string is inserted before the end of the
// root element of the slide part.
func withSlidePartModified(t *testing.T, src, dst, part, insert string) {
	t.Helper()
	in, err := zip.OpenReader(src)
	if err != nil {
		t.Fatal(err)
	}
	defer in.Close()

	out, err := os.Create(dst)
	if err != nil {
		t.Fatal(err)
	}
	zw := zip.NewWriter(out)
	for _, zf := range in.File {
		rc, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		if zf.Name == part {
			data = []byte(strings.Replace(string(data), "</p:sld>", insert+"</p:sld>", 1))
		}
		w, err := zw.CreateHeader(&zf.FileHeader)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(data); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	if err := out.Close(); err != nil {
		t.Fatal(err)
	}
}

// TestSlideTransitionTimingRoundTrip checks that the slide transition
// (p:transition) and the timing (p:timing) of the slide are preserved on
// save and on the next load (the double round trip).
func TestSlideTransitionTimingRoundTrip(t *testing.T) {
	dir := t.TempDir()
	in := filepath.Join(dir, "in.pptx")
	withSlidePartModified(t, filepath.Join("test", "textbreak.pptx"), in, "ppt/slides/slide1.xml",
		`<p:transition spd="med"><p:fade/></p:transition>`+
			`<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" fill="hold"/></p:par></p:tnLst></p:timing>`)

	out := filepath.Join(dir, "out.pptx")
	f, err := OpenFile(in)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	slideXML := string(readZipPart(t, out, "ppt/slides/slide1.xml"))
	if !strings.Contains(slideXML, `<p:transition spd="med">`) {
		t.Fatalf("the slide transition is lost on save:\n%s", slideXML)
	}
	if !strings.Contains(slideXML, `<p:timing>`) {
		t.Fatalf("the slide timing is lost on save:\n%s", slideXML)
	}

	// the double round trip: the transition and the timing are preserved on
	// the next load and the next save
	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	out2 := filepath.Join(dir, "out2.pptx")
	if err := f2.SaveAs(out2); err != nil {
		t.Fatal(err)
	}
	slideXML = string(readZipPart(t, out2, "ppt/slides/slide1.xml"))
	if !strings.Contains(slideXML, `<p:transition spd="med">`) || !strings.Contains(slideXML, `<p:timing>`) {
		t.Fatalf("the slide transition and the timing are lost on the second save:\n%s", slideXML)
	}
}

// TestRawFidelityRoundTrip checks that the elements of the slide that are
// not fully modeled by the API are preserved on the read-convert-write cycle
// (the cycle the save path performs): the raw content of the element (the
// gradient fills, the scheme colors, the effects, the tab stops, the arrows
// of the line, the 3d properties, the extension lists and so on) survives,
// and the modeled parts (the attributes, the colors, the sizes) are returned
// with their values.
func TestRawFidelityRoundTrip(t *testing.T) {
	const ns = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`

	t.Run("paragraphProperties", func(t *testing.T) {
		var d struct {
			PP *DecodeParagraphProperties `xml:"pPr"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><a:pPr marL="342900" indent="-342900" defTabSz="914400" eaLnBrk="1" fontAlgn="ctr" latinLnBrk="0" hangPunct="1" algn="r" rtl="1">`+
				`<a:lnSpc><a:spcPts val="2400"></a:spcPts></a:lnSpc>`+
				`<a:spcBef><a:spcPts val="120"></a:spcPts></a:spcBef>`+
				`<a:spcAft><a:spcPct val="150000"></a:spcPct></a:spcAft>`+
				`<a:buClrTx></a:buClrTx><a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr>`+
				`<a:buSzPct val="120000"></a:buSzPct><a:buSzTx></a:buSzTx><a:buSzPts spcPts="1400"></a:buSzPts>`+
				`<a:buFontTx></a:buFontTx><a:buFont typeface="Arial"></a:buFont><a:buAutoNum type="arabicPeriod" startAt="2"></a:buAutoNum>`+
				`<a:buChar char="*"></a:buChar><a:buBlip><a:blip r:embed="rId7"/></a:buBlip>`+
				`<a:tabLst><a:tab pos="457200" algn="r" led="dot" ledSz="100"></a:tab><a:tab pos="914400" algn="l"></a:tab></a:tabLst>`+
				`<a:defRPr sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>1</extData></ext></a:extLst>`+
				`</a:pPr></root>`,
			&d,
			func() interface{} {
				return &fragPP{newParagraphProperties(d.PP)}
			},
			`defTabSz="914400"`,
			`eaLnBrk="1"`,
			`fontAlgn="ctr"`,
			`latinLnBrk="0"`,
			`hangPunct="1"`,
			`<a:lnSpc><a:spcPts val="2400"></a:spcPts></a:lnSpc>`,
			`<a:spcBef><a:spcPts val="120"></a:spcPts></a:spcBef>`,
			`<a:spcAft><a:spcPct val="150000"></a:spcPct></a:spcAft>`,
			`<a:buClrTx></a:buClrTx>`,
			`<a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr>`,
			`<a:buSzPct val="120000"></a:buSzPct>`,
			`<a:buSzTx></a:buSzTx>`,
			`<a:buSzPts spcPts="1400"></a:buSzPts>`,
			`<a:buFontTx></a:buFontTx>`,
			`<a:buFont typeface="Arial"></a:buFont>`,
			`<a:buAutoNum type="arabicPeriod" startAt="2"></a:buAutoNum>`,
			`<a:buChar char="*"></a:buChar>`,
			`<a:buBlip><a:blip r:embed="rId7"/></a:buBlip>`,
			`<a:tabLst><a:tab pos="457200" algn="r" led="dot" ledSz="100"></a:tab><a:tab pos="914400" algn="l"></a:tab></a:tabLst>`,
			`sz="1400"`,
			`<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>1</extData></ext></a:extLst>`,
		)
	})

	t.Run("runProperties", func(t *testing.T) {
		var d struct {
			RP *DecodeRunProperties `xml:"rPr"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><a:rPr lang="en-US" sz="1800" b="1" u="sng" normalizeH="1">`+
				`<a:ln w="12700" cap="rnd"><a:solidFill><a:srgbClr val="000000"></a:srgbClr></a:solidFill><a:prstDash val="dash"></a:prstDash></a:ln>`+
				`<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`+
				`<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>`+
				`<a:effectDag></a:effectDag>`+
				`<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>`+
				`<a:uLnTx></a:uLnTx><a:uLn w="6350"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:uLn><a:uFillTx></a:uFillTx><a:uFill><a:srgbClr val="FF0000"/></a:uFill>`+
				`<a:latin typeface="Calibri"></a:latin><a:ea typeface="SimSun"></a:ea><a:cs typeface="Arial"></a:cs>`+
				`<a:sym typeface="Wingdings"></a:sym>`+
				`<a:hlinkClick r:id="rId2" tooltip="link"></a:hlinkClick>`+
				`<a:hlinkMouseOver r:id="rId3"></a:hlinkMouseOver>`+
				`<a:rtl typeface="Times New Roman"></a:rtl>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`+
				`</a:rPr></root>`,
			&d,
			func() interface{} {
				return &fragRP{newRunProperties(d.RP)}
			},
			`normalizeH="1"`,
			`<a:ln w="12700" cap="rnd"><a:solidFill><a:srgbClr val="000000"></a:srgbClr></a:solidFill><a:prstDash val="dash"></a:prstDash></a:ln>`,
			`<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`,
			`<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>`,
			`<a:effectDag></a:effectDag>`,
			`<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>`,
			`<a:uLnTx></a:uLnTx>`,
			`<a:uLn w="6350"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:uLn>`,
			`<a:uFillTx></a:uFillTx>`,
			`<a:uFill><a:srgbClr val="FF0000"/></a:uFill>`,
			`<a:latin typeface="Calibri"></a:latin>`,
			`<a:ea typeface="SimSun"></a:ea>`,
			`<a:cs typeface="Arial"></a:cs>`,
			`<a:sym typeface="Wingdings"></a:sym>`,
			`<a:hlinkClick r:id="rId2" tooltip="link"></a:hlinkClick>`,
			`<a:hlinkMouseOver r:id="rId3"></a:hlinkMouseOver>`,
			`<a:rtl typeface="Times New Roman"></a:rtl>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
	})

	t.Run("line", func(t *testing.T) {
		var d struct {
			Ln *DecodeLine `xml:"ln"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><a:ln w="25400" cap="rnd" cmpd="sng" algn="ctr">`+
				`<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:pathFill rect="rect"/></a:gradFill>`+
				`<a:prstDash val="lgDash"></a:prstDash>`+
				`<a:custDash><a:fillToLst><a:fillTo pos="100000"/></a:fillToLst></a:custDash>`+
				`<a:round></a:round>`+
				`<a:headEnd type="triangle" w="med" len="med" adj="50000"></a:headEnd>`+
				`<a:tailEnd type="stealth" w="lg" len="lg"></a:tailEnd>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`+
				`</a:ln></root>`,
			&d,
			func() interface{} {
				return &fragLn{newLine(d.Ln)}
			},
			`w="25400"`,
			`cap="rnd"`,
			`cmpd="sng"`,
			`algn="ctr"`,
			`<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:pathFill rect="rect"/></a:gradFill>`,
			`<a:prstDash val="lgDash"></a:prstDash>`,
			`<a:custDash><a:fillToLst><a:fillTo pos="100000"/></a:fillToLst></a:custDash>`,
			`<a:round></a:round>`,
			`<a:headEnd type="triangle" w="med" len="med" adj="50000"></a:headEnd>`,
			`<a:tailEnd type="stealth" w="lg" len="lg"></a:tailEnd>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
	})

	t.Run("shapeProperties", func(t *testing.T) {
		const xfrm = `<a:xfrm rot="1080000" flipH="1"><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>`
		run := func(t *testing.T, frag string, wants ...string) {
			t.Helper()
			var d struct {
				SP *DecodeShapeProperties `xml:"spPr"`
			}
			fidelityFragRoundTrip(t, `<root `+ns+`><p:spPr>`+frag+`</p:spPr></root>`, &d,
				func() interface{} {
					return &fragSP{newShapeProperties(d.SP)}
				}, wants...)
		}

		run(t,
			xfrm+
				`<a:gradFill rotWithShape="0"><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>`+
				`<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"></a:srgbClr></a:solidFill></a:ln>`+
				`<a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>`+
				`<a:effectDag></a:effectDag>`+
				`<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>`+
				`<a:sp3d><a:bevelT w="76200" h="76200" prst="circle"/></a:sp3d>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
			`rot="1080000"`,
			`flipH="1"`,
			`prst="roundRect"`,
			`<a:gradFill rotWithShape="0"><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>`,
			`<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"></a:srgbClr></a:solidFill></a:ln>`,
			`<a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>`,
			`<a:effectDag></a:effectDag>`,
			`<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>`,
			`<a:sp3d><a:bevelT w="76200" h="76200" prst="circle"/></a:sp3d>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
		run(t,
			xfrm+
				`<a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`,
			`<a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`,
		)
		run(t,
			xfrm+
				`<a:solidFill><a:schemeClr val="accent1"><a:tint val="75000"><a:shade val="100000"/></a:tint></a:schemeClr></a:solidFill>`,
			`<a:solidFill><a:schemeClr val="accent1"><a:tint val="75000"><a:shade val="100000"/></a:tint></a:schemeClr></a:solidFill>`,
		)
	})

	t.Run("textBodyProperties", func(t *testing.T) {
		var d struct {
			TB *DecodeTextBody `xml:"txBody"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><p:txBody>`+
				`<a:bodyPr wrap="square" numCol="2" spcCol="914400" rtl="1" fontAlgn="auto" upright="1" compatLnSpc="1" forceAA="1" nlStop="1">`+
				`<a:prstTxWarp prst="textArchForwards"><a:avLst><a:gd name="tIns" fmla="val 50000"></a:gd></a:avLst></a:prstTxWarp>`+
				`<a:noAutofit></a:noAutofit>`+
				`<a:scene3d><a:camera prst="orthographicFront"/></a:scene3d>`+
				`<a:sp3d></a:sp3d>`+
				`<a:flatTx></a:flatTx>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`+
				`</a:bodyPr>`+
				`<a:p/>`+
				`</p:txBody></root>`,
			&d,
			func() interface{} {
				return &fragTB{newTextBody(d.TB)}
			},
			`numCol="2"`,
			`spcCol="914400"`,
			`rtl="1"`,
			`fontAlgn="auto"`,
			`upright="1"`,
			`compatLnSpc="1"`,
			`forceAA="1"`,
			`nlStop="1"`,
			`<a:prstTxWarp prst="textArchForwards"><a:avLst><a:gd name="tIns" fmla="val 50000"></a:gd></a:avLst></a:prstTxWarp>`,
			`<a:noAutofit></a:noAutofit>`,
			`<a:scene3d><a:camera prst="orthographicFront"/></a:scene3d>`,
			`<a:sp3d></a:sp3d>`,
			`<a:flatTx></a:flatTx>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
	})

	t.Run("background", func(t *testing.T) {
		run := func(t *testing.T, frag string, wants ...string) {
			t.Helper()
			var d struct {
				BG *DecodeBackground `xml:"bg"`
			}
			fidelityFragRoundTrip(t, `<root `+ns+`><p:bg>`+frag+`</p:bg></root>`, &d,
				func() interface{} {
					return &fragBG{newBG(d.BG)}
				}, wants...)
		}

		run(t,
			`<p:bgPr>`+
				`<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`+
				`<a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>`+
				`<a:effectDag></a:effectDag>`+
				`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`+
				`</p:bgPr>`,
			`<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`,
			`<a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>`,
			`<a:effectDag></a:effectDag>`,
			`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
		run(t,
			`<p:bgPr><a:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/><a:extLst/></p:bgPr>`,
			`<a:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`,
		)
		run(t,
			`<p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>`,
			`<p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>`,
		)
	})

	t.Run("nonVisualProperties", func(t *testing.T) {
		var d struct {
			NV *decodeNonVisualProperties `xml:"nvPr"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><p:nvPr>`+
				`<p:ph type="media" orient="vert" sz="half" idx="1"/>`+
				`<p:custDataLst><p:custData name="p14_video"><a:videoFile r:link="rId2"/><p14:media r:embed="rId3"/></p:custData></p:custDataLst>`+
				`<p:extLst><p14:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></p:extLst>`+
				`</p:nvPr></root>`,
			&d,
			func() interface{} {
				return &fragNV{newNonVisualProperties(d.NV)}
			},
			`type="media"`,
			`orient="vert"`,
			`sz="half"`,
			`idx="1"`,
			`<p:custDataLst><p:custData name="p14_video"><a:videoFile r:link="rId2"/><p14:media r:embed="rId3"/></p:custData></p:custDataLst>`,
			`<p:extLst><p14:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></p:extLst>`,
		)
	})

	t.Run("commonNonVisualProperties", func(t *testing.T) {
		var d struct {
			CN *decodeCommonNonVisualProperties `xml:"cNvPr"`
		}
		fidelityFragRoundTrip(t,
			`<root `+ns+`><p:cNvPr id="5" name="Link 4" descr="the description" hidden="0" title="the title">`+
				`<a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump" tooltip="next"></a:hlinkClick>`+
				`<a:hlinkHover r:id="rId3" tooltip="hover"></a:hlinkHover>`+
				`<a:extLst><p15:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></a:extLst>`+
				`</p:cNvPr></root>`,
			&d,
			func() interface{} {
				return &fragCN{newCommonNonVisualProperties(d.CN)}
			},
			`id="5"`,
			`name="Link 4"`,
			`descr="the description"`,
			`hidden="0"`,
			`title="the title"`,
			`<a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump" tooltip="next"></a:hlinkClick>`,
			`<a:hlinkHover r:id="rId3" tooltip="hover"></a:hlinkHover>`,
			`<a:extLst><p15:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></a:extLst>`,
		)
	})
}

// withSlidePartEdited provides a function to copy the pptx file with the
// given string replacements (the old string, the new string) applied to
// the given part.
func withSlidePartEdited(t *testing.T, src, dst, part string, replaces ...[2]string) {
	t.Helper()
	in, err := zip.OpenReader(src)
	if err != nil {
		t.Fatal(err)
	}
	defer in.Close()

	out, err := os.Create(dst)
	if err != nil {
		t.Fatal(err)
	}
	zw := zip.NewWriter(out)
	for _, zf := range in.File {
		rc, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		if zf.Name == part {
			s := string(data)
			for _, r := range replaces {
				s = strings.Replace(s, r[0], r[1], 1)
			}
			data = []byte(s)
		}
		w, err := zw.CreateHeader(&zf.FileHeader)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(data); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	if err := out.Close(); err != nil {
		t.Fatal(err)
	}
}

// TestFidelityRichSlideRoundTrip checks that a rich slide (the background
// with the picture fill and the effects, the shape with the style reference
// and the 3d properties, the run properties with the gradient fill and the
// effects, the bullet of the paragraph with the scheme color and the tab
// stops, the text effect of the text body, the transition and the timing,
// the custom data and the controls) is preserved on save and on the next
// load (the double round trip), the slide is rewritten by the model (the
// text is replaced by the API).
func TestFidelityRichSlideRoundTrip(t *testing.T) {
	const p14NS = `xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" `
	const p15NS = `xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" `

	const richShape = `<p:sp>` +
		`<p:nvSpPr>` +
		`<p:cNvPr id="100" name="Rich Shape 1" descr="the description" hidden="0">` +
		`<a:hlinkHover r:id="rId99" tooltip="hover"/>` +
		`</p:cNvPr>` +
		`<p:cNvSpPr/>` +
		`<p:nvPr>` +
		`<p:ph type="body" orient="vert" sz="half" idx="3"/>` +
		`<p:custDataLst><p:custData name="p14_video"><a:videoFile r:link="rId98"/><p14:media r:embed="rId97"/></p:custData></p:custDataLst>` +
		`<p:extLst><p14:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></p:extLst>` +
		`</p:nvPr>` +
		`</p:nvSpPr>` +
		`<p:spPr>` +
		`<a:xfrm rot="1080000" flipH="1"><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>` +
		`<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>` +
		`<a:solidFill><a:schemeClr val="accent1"><a:tint val="75000"><a:shade val="100000"/></a:tint></a:schemeClr></a:solidFill>` +
		`<a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/><a:round/><a:headEnd type="triangle" w="med" len="med" adj="50000"/><a:tailEnd type="stealth" w="lg" len="lg"/></a:ln>` +
		`<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>` +
		`<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>` +
		`<a:sp3d><a:bevelT w="76200" h="76200" prst="circle"/></a:sp3d>` +
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>sp</extData></ext></a:extLst>` +
		`</p:spPr>` +
		`<p:style>` +
		`<a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>` +
		`<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>` +
		`<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>` +
		`<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>` +
		`</p:style>` +
		`<p:txBody>` +
		`<a:bodyPr wrap="square" numCol="2" spcCol="914400" fontAlgn="ctr">` +
		`<a:prstTxWarp prst="textArchForwards"><a:avLst><a:gd name="tIns" fmla="val 50000"/></a:avLst></a:prstTxWarp>` +
		`<a:normAutofit fontScale="90000" lnSpcReduction="10000" spcBefReduction="5000" spcAftReduction="2500"><a:ea typeface="SimSun"/></a:normAutofit>` +
		`<a:flatTx/>` +
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>tb</extData></ext></a:extLst>` +
		`</a:bodyPr>` +
		`<a:lstStyle/>` +
		`<a:p>` +
		`<a:pPr marL="342900" indent="-342900" algn="ctr" defTabSz="914400" eaLnBrk="1">` +
		`<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>` +
		`<a:spcBef><a:spcPts val="120"/></a:spcBef>` +
		`<a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr>` +
		`<a:buSzPct val="120000"/>` +
		`<a:buSzPts spcPts="1400"/>` +
		`<a:buFont typeface="Arial"/>` +
		`<a:buAutoNum type="arabicPeriod" startAt="2"/>` +
		`<a:buChar char="*"/>` +
		`<a:tabLst><a:tab pos="457200" algn="r" led="dot" ledSz="100"/><a:tab pos="914400" algn="l"/></a:tabLst>` +
		`<a:defRPr sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr>` +
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>p</extData></ext></a:extLst>` +
		`</a:pPr>` +
		`<a:r>` +
		`<a:rPr lang="en-US" sz="1800" b="1" u="sng" normalizeH="1">` +
		`<a:ln w="12700" cap="rnd"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>` +
		`<a:gradFill rotWithShape="1" flip="horz"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>` +
		`<a:effectLst><a:glow rad="40000"><a:srgbClr val="FFFF00"><a:alpha val="50000"/></a:srgbClr></a:glow></a:effectLst>` +
		`<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>` +
		`<a:uLn w="6350"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:uLn>` +
		`<a:uFill><a:srgbClr val="FF0000"/></a:uFill>` +
		`<a:latin typeface="Calibri"/><a:ea typeface="SimSun"/><a:cs typeface="Arial"/><a:sym typeface="Wingdings"/>` +
		`<a:hlinkClick r:id="rId96" tooltip="link"/>` +
		`<a:rtl typeface="Times New Roman"/>` +
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>r</extData></ext></a:extLst>` +
		`</a:rPr>` +
		`<a:t>Rich text</a:t>` +
		`</a:r>` +
		`<a:endParaRPr lang="en-US"><a:ln w="6350"><a:noFill/></a:ln></a:endParaRPr>` +
		`</a:p>` +
		`</p:txBody>` +
		`</p:sp>` +
		`<p:sp>` +
		`<p:nvSpPr>` +
		`<p:cNvPr id="101" name="Pattern Shape"/>` +
		`<p:cNvSpPr/>` +
		`<p:nvPr/>` +
		`</p:nvSpPr>` +
		`<p:spPr>` +
		`<a:xfrm><a:off x="914400" y="3657600"/><a:ext cx="1828800" cy="914400"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
		`<a:pattFill prst="lt5Diag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:schemeClr val="bg1"/></a:bgClr></a:pattFill>` +
		`<a:ln w="12700"><a:gradFill flip="vert"><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill></a:ln>` +
		`</p:spPr>` +
		`</p:sp>`

	var wants = []string{
		// the root of the part keeps the namespaces injected by the test
		p14NS + p15NS,
		// the background with the picture fill, the effects and the extensions
		`<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId95"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`,
		`<a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>`,
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>bg</extData></ext></a:extLst>`,
		// the common non-visual properties of the shape
		`<p:cNvPr id="100" name="Rich Shape 1" descr="the description" hidden="0">`,
		`<a:hlinkHover r:id="rId99" tooltip="hover"/>`,
		// the placeholder and the custom data list of the non-visual properties
		`<p:ph idx="3" type="body" orient="vert" sz="half"/>`,
		`<p:custDataLst><p:custData name="p14_video"><a:videoFile r:link="rId98"/><p14:media r:embed="rId97"/></p:custData></p:custDataLst>`,
		`<p:extLst><p14:creationId val="{1F4D45AE-0F48-43C8-8B04-24F077ABF4A7}"/></p:extLst>`,
		// the preset geometry with the adjust values
		`<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>`,
		// the scheme color of the solid fill with the modifiers
		`<a:solidFill><a:schemeClr val="accent1"><a:tint val="75000"><a:shade val="100000"/></a:tint></a:schemeClr></a:solidFill>`,
		// the line with the dash, the join and the arrows
		`<a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/><a:round/><a:headEnd type="triangle" w="med" len="med" adj="50000"/><a:tailEnd type="stealth" w="lg" len="lg"/></a:ln>`,
		// the 3d properties and the extension list of the shape
		`<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>`,
		`<a:sp3d><a:bevelT w="76200" h="76200" prst="circle"/></a:sp3d>`,
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>sp</extData></ext></a:extLst>`,
		// the style reference of the shape
		`<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>`,
		// the text body properties with the text effect and the normal autofit
		`<a:bodyPr wrap="square" numCol="2" spcCol="914400" fontAlgn="ctr">`,
		`<a:prstTxWarp prst="textArchForwards"><a:avLst><a:gd name="tIns" fmla="val 50000"/></a:avLst></a:prstTxWarp>`,
		`<a:normAutofit fontScale="90000" lnSpcReduction="10000" spcBefReduction="5000" spcAftReduction="2500"><a:ea typeface="SimSun"/></a:normAutofit>`,
		`<a:flatTx/>`,
		// the paragraph properties with the bullet and the tab stops
		`<a:pPr indent="-342900" marL="342900" algn="ctr" defTabSz="914400" eaLnBrk="1">`,
		`<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>`,
		`<a:spcBef><a:spcPts val="120"/></a:spcBef>`,
		`<a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr>`,
		`<a:buSzPct val="120000"/>`,
		`<a:buSzPts spcPts="1400"/>`,
		`<a:buFont typeface="Arial"/>`,
		`<a:buAutoNum type="arabicPeriod" startAt="2"/>`,
		`<a:buChar char="*"/>`,
		`<a:tabLst><a:tab pos="457200" algn="r" led="dot" ledSz="100"/><a:tab pos="914400" algn="l"/></a:tabLst>`,
		`<a:defRPr sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr>`,
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>p</extData></ext></a:extLst>`,
		// the run properties with the gradient fill, the effects and the fonts
		`<a:rPr b="1" lang="en-US" sz="1800" u="sng" normalizeH="1">`,
		`<a:ln w="12700" cap="rnd"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>`,
		`<a:gradFill rotWithShape="1" flip="horz"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`,
		`<a:effectLst><a:glow rad="40000"><a:srgbClr val="FFFF00"><a:alpha val="50000"/></a:srgbClr></a:glow></a:effectLst>`,
		`<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>`,
		`<a:uLn w="6350"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:uLn>`,
		`<a:uFill><a:srgbClr val="FF0000"/></a:uFill>`,
		`<a:latin typeface="Calibri"/><a:ea typeface="SimSun"/><a:cs typeface="Arial"/><a:sym typeface="Wingdings"/>`,
		`<a:hlinkClick r:id="rId96" tooltip="link"/>`,
		`<a:rtl typeface="Times New Roman"/>`,
		`<a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>r</extData></ext></a:extLst>`,
		`<a:t>Rich text</a:t>`,
		`<a:endParaRPr lang="en-US"><a:ln w="6350"><a:noFill/></a:ln></a:endParaRPr>`,
		// the second shape with the patterned fill and the gradient line
		`<p:cNvPr id="101" name="Pattern Shape"/>`,
		`<a:pattFill prst="lt5Diag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:schemeClr val="bg1"/></a:bgClr></a:pattFill>`,
		`<a:ln w="12700"><a:gradFill flip="vert"><a:gsLst><a:gs pos="0"><a:srgbClr val="123456"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill></a:ln>`,
		// the custom data list and the controls of the common slide data
		`<p:custDataLst><p:custData name="myApp"><a:val val="42"/></p:custData></p:custDataLst>`,
		`<p:controls><p:oleObj spid="100" id="1"/></p:controls>`,
		// the transition and the timing of the slide
		`<p:transition spd="fast" advClick="0" advTm="5000"><p:fade/></p:transition>`,
		`<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" fill="hold"/></p:par></p:tnLst></p:timing>`,
	}

	check := func(t *testing.T, path string, edited string) {
		t.Helper()
		slideXML := string(readZipPart(t, path, "ppt/slides/slide1.xml"))
		for _, want := range wants {
			if !strings.Contains(slideXML, want) {
				t.Fatalf("the part of the slide is lost on save:\nwant %q in:\n%s", want, slideXML)
			}
		}
		if !strings.Contains(slideXML, edited) {
			t.Fatalf("the replacement is lost on save:\nwant %q in:\n%s", edited, slideXML)
		}
	}

	dir := t.TempDir()
	in := filepath.Join(dir, "in.pptx")
	withSlidePartEdited(t, filepath.Join("test", "textbreak.pptx"), in, "ppt/slides/slide1.xml",
		[2]string{`<p:sld `, `<p:sld ` + p14NS + p15NS},
		[2]string{`<p:spTree>`, `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId95"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst><a:outerShdw><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst><a:extLst><ext uri="{7A6F044F-7C01-43C8-8B04-24F077ABF4A7}"><extData>bg</extData></ext></a:extLst></p:bgPr></p:bg><p:spTree>`},
		[2]string{`</p:spTree>`, richShape + `</p:spTree>`},
		[2]string{`</p:cSld>`, `<p:custDataLst><p:custData name="myApp"><a:val val="42"/></p:custData></p:custDataLst><p:controls><p:oleObj spid="100" id="1"/></p:controls></p:cSld>`},
		[2]string{`</p:sld>`, `<p:transition spd="fast" advClick="0" advTm="5000"><p:fade/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" fill="hold"/></p:par></p:tnLst></p:timing></p:sld>`},
	)

	// the first round trip: the slide is rewritten by the model (the text
	// is replaced by the API)
	out := filepath.Join(dir, "out.pptx")
	f, err := OpenFile(in)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	if n, err := f.ReplaceText("Line two", "Line two (edited)"); err != nil || n != 1 {
		t.Fatalf("replace the text: n=%d err=%v", n, err)
	}
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	check(t, out, "Line two (edited)")

	// the double round trip: the saved file is loaded again and saved again
	// (the slide is rewritten by the model)
	out2 := filepath.Join(dir, "out2.pptx")
	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	if n, err := f2.ReplaceText("Line two (edited)", "Line two (edited twice)"); err != nil || n != 1 {
		t.Fatalf("replace the text again: n=%d err=%v", n, err)
	}
	if err := f2.SaveAs(out2); err != nil {
		t.Fatal(err)
	}
	check(t, out2, "Line two (edited twice)")
}
