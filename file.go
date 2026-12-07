// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"bytes"
	_ "embed"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"sort"
	"strings"
	"sync"
)

// NewFile provides a function to create new file by default template.
// For example:
//
//	f := NewFile()
func NewFile(opts ...Options) *File {
	f := newFile()
	f.Pkg.Store(defaultXMLPathRels, []byte(xml.Header+templateRels))
	f.Pkg.Store(defaultXMLPathDocPropsApp, []byte(xml.Header+templateDocpropsApp))
	f.Pkg.Store(defaultXMLPathDocPropsCore, []byte(xml.Header+templateDocpropsCore))
	f.Pkg.Store(defaultXMLPathPresentationRels, []byte(xml.Header+templatePresentationRels))
	f.Pkg.Store(defaultXMLPathTheme, []byte(xml.Header+templateTheme))
	f.Pkg.Store(defaultXMLPathSlideMaster, []byte(xml.Header+templateSlideMaster))
	f.Pkg.Store(defaultXMLPathSlideMasterRels, []byte(xml.Header+templateSlideMasterRels))
	f.Pkg.Store(defaultXMLPathSlideLayout, []byte(xml.Header+templateSlideLayout))
	f.Pkg.Store(defaultXMLPathSlideLayoutRels, []byte(xml.Header+templateSlideLayoutRels))
	f.Pkg.Store(defaultXMLPathSlide, []byte(xml.Header+TemplateSlide))
	f.Pkg.Store(defaultXMLPathSlideRels, []byte(xml.Header+TemplateSlideRels))
	f.Pkg.Store(defaultXMLPathPresentation, []byte(xml.Header+templatePresentation))
	f.Pkg.Store(defaultXMLPathPresProps, []byte(xml.Header+templatePresProps))
	f.Pkg.Store(defaultXMLPathContentTypes, []byte(xml.Header+templateContentTypes))
	f.SlideCount = 1
	f.ContentTypes, _ = f.contentTypesReader()
	f.Presentation, _ = f.presentationReader()
	f.Relationships = sync.Map{}
	rels, _ := f.relsReader(defaultXMLPathPresentationRels)
	f.Relationships.Store(defaultXMLPathPresentationRels, rels)
	f.slideMap[defaultXMLSlideID] = defaultXMLPathSlide
	slide, _ := f.slideReader(defaultXMLSlideID)
	f.Slide.Store(defaultXMLPathSlide, slide)
	f.Theme, _ = f.themeReader()
	f.options = f.getOptions(opts...)
	return f
}

// Save provides a function to save the presentation with origin path of the file
func (f *File) Save() error {
	if f.Path == "" {
		return ErrSave
	}

	return f.SaveAs(f.Path)
}

// SaveAs provides a function to create or update to a presentation at the provided path.
func (f *File) SaveAs(name string) error {
	if len(name) > MaxFilePathLength {
		return ErrMaxFilePathLength
	}
	contentType, ok := supportedContentTypes[strings.ToLower(filepath.Ext(name))]
	if !ok {
		return ErrPresentationFileFormat
	}
	f.Path = name
	if err := f.setContentTypePartProjectExtensions(contentType); err != nil {
		return err
	}
	file, err := os.OpenFile(filepath.Clean(name), os.O_WRONLY|os.O_TRUNC|os.O_CREATE, os.ModePerm)
	if err != nil {
		return err
	}
	defer file.Close()
	return f.writeZip(file)
}

// writeZip provides a function to write the zip archive of the presentation
// to the given writer.
func (f *File) writeZip(w io.Writer) error {
	zw := f.ZipWriter(w)
	if err := f.writeToZip(zw); err != nil {
		return err
	}
	return zw.Close()
}

// Close closes and cleanup the open temporary file for the presentation.
func (f *File) Close() error {
	var firstErr error

	f.tempFiles.Range(func(k, v interface{}) bool {
		if err := os.Remove(v.(string)); err != nil && firstErr == nil {
			firstErr = err
		}
		return true
	})
	f.tempFiles.Clear()

	return firstErr
}

// writeToZip provides a function to write to ZipWriter.
func (f *File) writeToZip(zw ZipWriter) error {
	f.contentTypesWriter()
	f.presentationWriter()
	f.slideWriter()
	f.notesSlideWriter()
	f.relsWriter()
	f.themeWriter()

	var (
		n                int
		err              error
		files, tempFiles []string
	)
	f.Pkg.Range(func(path, content interface{}) bool {
		files = append(files, path.(string))
		return true
	})
	sort.Sort(sort.Reverse(sort.StringSlice(files)))
	for _, path := range files {
		var fi io.Writer
		if fi, err = zw.Create(path); err != nil {
			break
		}
		content, _ := f.Pkg.Load(path)
		if n, err = fi.Write(content.([]byte)); int64(n) > math.MaxUint32 {
			f.zip64Entries = append(f.zip64Entries, path)
		}
	}
	f.tempFiles.Range(func(path, content interface{}) bool {
		if _, ok := f.Pkg.Load(path); ok {
			return true
		}
		tempFiles = append(tempFiles, path.(string))
		return true
	})
	sort.Sort(sort.Reverse(sort.StringSlice(tempFiles)))
	for _, path := range tempFiles {
		var fi io.Writer
		if fi, err = zw.Create(path); err != nil {
			break
		}
		if n, err = fi.Write(f.readBytes(path)); int64(n) > math.MaxUint32 {
			f.zip64Entries = append(f.zip64Entries, path)
		}
	}
	return err
}

// setContentTypePartProjectExtensions provides a function to set the content
// type for relationship parts and the main document part.
func (f *File) setContentTypePartProjectExtensions(contentType string) error {
	content, err := f.contentTypesReader()
	if err != nil {
		return err
	}
	content.mu.Lock()
	defer content.mu.Unlock()

	for idx, o := range content.Overrides {
		if o.PartName == "/"+defaultXMLPathPresentation {
			content.Overrides[idx].ContentType = contentType
		}
	}

	return err
}

// contentTypesWriter provides a function to save [Content_Types].xml after
// serialize structure.
func (f *File) contentTypesWriter() {
	if f.ContentTypes == nil {
		return
	}
	// keep the origin part bytes when the content types are not changed, so
	// the saved file stays identical to the origin one
	unchanged := false
	f.ContentTypes.mu.Lock()
	if content, ok := f.Pkg.Load(defaultXMLPathContentTypes); ok {
		c := contentTypes{}
		if err := xml.Unmarshal(namespaceStrictToTransitional(content.([]byte)), &c); err == nil {
			unchanged = contentTypesEqual(f.ContentTypes, &c)
		}
	}
	f.ContentTypes.mu.Unlock()
	if unchanged {
		return
	}
	output, _ := xml.Marshal(f.ContentTypes)
	f.saveFileList(defaultXMLPathContentTypes, output)
}

// contentTypesEqual reports whether the two content types structures are
// equal.
func contentTypesEqual(a, b *contentTypes) bool {
	if len(a.Defaults) != len(b.Defaults) || len(a.Overrides) != len(b.Overrides) {
		return false
	}
	for i := range a.Defaults {
		if a.Defaults[i] != b.Defaults[i] {
			return false
		}
	}
	for i := range a.Overrides {
		if a.Overrides[i] != b.Overrides[i] {
			return false
		}
	}
	return true
}

// presentationWriter provides a function to save presentation.xml after serialize structure.
func (f *File) presentationWriter() {
	newSlideID := func(s decodeSlideID) encodeSlideID {
		return encodeSlideID{
			SlideID:        s.SlideID,
			RelationshipID: s.RelationshipID,
		}
	}

	if f.Presentation != nil {
		if f.Presentation.DecodeAlternateContent != nil {
			f.Presentation.AlternateContent = &alternateContent{
				Content: f.Presentation.DecodeAlternateContent.Content,
				XMLNSMC: SourceRelationshipCompatibility.Value,
			}
		}
		f.Presentation.DecodeAlternateContent = nil

		slides := make([]encodeSlideID, len(f.Presentation.Slides.Slide))

		for i, s := range f.Presentation.Slides.Slide {
			slides[i] = newSlideID(s)
		}

		masters := make([]encodeSlideID, len(f.Presentation.MasterSlide.MasterSlide))

		for i, m := range f.Presentation.MasterSlide.MasterSlide {
			masters[i] = newSlideID(m)
		}

		var notesMaster *encodeNotesMasterList
		if len(f.Presentation.NotesMaster.NotesMaster.RelationshipID) > 0 {
			notesMaster = &encodeNotesMasterList{
				NotesMaster: encodeNotesMasterID{
					RelationshipID: f.Presentation.NotesMaster.NotesMaster.RelationshipID,
				},
			}
		}

		output, _ := xml.Marshal(&encodePresentation{
			XMLName:  f.Presentation.XMLName,
			XMLNSA:   NameSpaceDrawingML.Value,
			XMLNSP:   NameSpacePresentationML.Value,
			XMLNSR:   SourceRelationship.Value,
			XMLNSP14: NameSpacePowerPointR14.Value,
			XMLNSP15: NameSpacePowerPointR15.Value,
			XMLNSMC:  SourceRelationshipCompatibility.Value,
			MasterSlide: encodeMasterSlideList{
				MasterSlide: masters,
			},
			NotesMaster:      notesMaster,
			Slides:           &encodeSlideList{Slide: slides},
			SlideSize:        f.Presentation.SlideSize,
			NotesSize:        f.Presentation.NotesSize,
			DefaultTextStyle: f.Presentation.DefaultTextStyle,
			ExtList:          f.Presentation.ExtList,
		})
		f.saveFileList(f.getPresentationPath(), replaceRelationshipsBytes(f.replaceNameSpaceBytes(f.getPresentationPath(), output)))
	}
}

// replaceRelationshipsBytes; Some tools that read presentation files have very
// strict requirements about the structure of the input XML. This function is
// a horrible hack to fix that after the XML marshalling is completed.
func replaceRelationshipsBytes(content []byte) []byte {
	sourceXmlns := []byte(`xmlns:relationships="http://schemas.openxmlformats.org/officeDocument/2006/relationships" relationships`)
	targetXmlns := []byte("r")
	return bytesReplace(content, sourceXmlns, targetXmlns, -1)
}

// replaceNameSpaceBytes restores the origin root element attributes (the
// namespaces and the other attributes) of the part, so the serialized part
// keeps its origin root element.
func (f *File) replaceNameSpaceBytes(path string, content []byte) []byte {
	attrs, ok := f.xmlAttr.Load(path)
	if !ok {
		return content
	}
	attrList := attrs.([]xml.Attr)
	if len(attrList) == 0 {
		return content
	}
	idx := bytes.IndexByte(content, '>')
	if idx == -1 {
		return content
	}
	nameEnd := bytes.IndexAny(content[1:idx], " /")
	if nameEnd == -1 {
		return content
	}
	result := make([]byte, 0, len(content))
	result = append(result, content[:nameEnd+1]...)
	result = append(result, ' ')
	result = append(result, genXMLNamespace(attrList)...)
	result = append(result, content[idx+1:]...)
	return result
}

// genXMLNamespace generate serialized XML attributes with a multi namespace
// by given element attributes.
func genXMLNamespace(attr []xml.Attr) string {
	var rootElement string
	for _, v := range attr {
		if lastSpace := getXMLNamespace(v.Name.Space, attr); lastSpace != "" {
			if lastSpace == NameSpaceXML {
				lastSpace = "xml"
			}
			rootElement += fmt.Sprintf("%s:%s=\"%s\" ", lastSpace, v.Name.Local, v.Value)
			continue
		}
		rootElement += fmt.Sprintf("%s=\"%s\" ", v.Name.Local, v.Value)
	}
	return strings.TrimSpace(rootElement) + ">"
}

// themeWriter provides a function to save xl/theme/theme1.xml after serialize
// structure.
func (f *File) themeWriter() {
	newColor := func(c *decodeComplexTypeColor) complexTypeColor {
		return complexTypeColor{
			ScrgbColor:  c.ScrgbColor,
			SrgbColor:   c.SrgbColor,
			HslColor:    c.HslColor,
			SystemColor: c.SystemColor,
			SchemeColor: c.SchemeColor,
			PresetColor: c.PresetColor,
		}
	}
	newFontScheme := func(c *decodeFontCollection) fontCollection {
		return fontCollection{
			Latin: c.Latin,
			Ea:    c.Ea,
			Cs:    c.Cs,
			Font:  c.Font,
		}
	}
	if f.Theme != nil {
		output, _ := xml.Marshal(theme{
			XMLNSa: NameSpaceDrawingML.Value,
			XMLNSr: SourceRelationship.Value,
			Name:   f.Theme.Name,
			ThemeElements: baseStyles{
				ColorScheme: colorScheme{
					Name:     f.Theme.ThemeElements.ColorScheme.Name,
					Dk1:      newColor(&f.Theme.ThemeElements.ColorScheme.Dk1),
					Lt1:      newColor(&f.Theme.ThemeElements.ColorScheme.Lt1),
					Dk2:      newColor(&f.Theme.ThemeElements.ColorScheme.Dk2),
					Lt2:      newColor(&f.Theme.ThemeElements.ColorScheme.Lt2),
					Accent1:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent1),
					Accent2:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent2),
					Accent3:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent3),
					Accent4:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent4),
					Accent5:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent5),
					Accent6:  newColor(&f.Theme.ThemeElements.ColorScheme.Accent6),
					Hlink:    newColor(&f.Theme.ThemeElements.ColorScheme.Hlink),
					FolHlink: newColor(&f.Theme.ThemeElements.ColorScheme.FolHlink),
				},
				FontScheme: fontScheme{
					Name:      f.Theme.ThemeElements.FontScheme.Name,
					MajorFont: newFontScheme(&f.Theme.ThemeElements.FontScheme.MajorFont),
					MinorFont: newFontScheme(&f.Theme.ThemeElements.FontScheme.MinorFont),
				},
				FormatScheme: styleMatrix{
					Name:            f.Theme.ThemeElements.FormatScheme.Name,
					FillStyleList:   f.Theme.ThemeElements.FormatScheme.FillStyleList,
					LineStyleList:   f.Theme.ThemeElements.FormatScheme.LineStyleList,
					EffectStyleList: f.Theme.ThemeElements.FormatScheme.EffectStyleList,
					BgFillStyleList: f.Theme.ThemeElements.FormatScheme.BgFillStyleList,
				},
			},
			ObjectDefaults:    f.Theme.ObjectDefaults,
			ExtraClrSchemeLst: f.Theme.ExtraClrSchemeLst,
		})
		f.saveFileList(defaultXMLPathTheme, f.replaceNameSpaceBytes(defaultXMLPathTheme, output))
	}
}

// relsWriter provides a function to save relationships after serialize structure.
func (f *File) relsWriter() {
	f.Relationships.Range(func(path, rel interface{}) bool {
		if rel != nil {
			rels := rel.(*relationships)
			// keep the origin part bytes when the relationship list is not
			// changed, so the saved file stays identical to the origin one
			rels.mu.Lock()
			unchanged := false
			if content, ok := f.Pkg.Load(path.(string)); ok {
				c := relationships{}
				if err := xml.Unmarshal(namespaceStrictToTransitional(content.([]byte)), &c); err == nil {
					unchanged = relationshipsEqual(rels.Relationships, c.Relationships)
				}
			}
			rels.mu.Unlock()
			if unchanged {
				return true
			}
			output, _ := xml.Marshal(rels)
			if strings.HasPrefix(path.(string), "ppt/slides/_rels/slide") {
				output = f.replaceNameSpaceBytes(path.(string), output)
			}
			f.saveFileList(path.(string), replaceRelationshipsBytes(output))
		}
		return true
	})
}

// relationshipsEqual reports whether the two relationship lists are equal.
func relationshipsEqual(a, b []relationship) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}

// newHyperlink provides a function to convert the decode hyperlink to the
// hyperlink.
func newHyperlink(dh *Hyperlink) *encodeHyperlink {
	if dh == nil {
		return nil
	}

	return &encodeHyperlink{
		ID:      dh.ID,
		Action:  dh.Action,
		Tooltip: dh.Tooltip,
	}
}

// newGroupShape provides a function to convert the decode group shape to
// the encode group shape (the children in the document order).
func newGroupShape(dg *decodeGroupShape) *encodeGroupShape {
	if dg == nil {
		return nil
	}

	var (
		shapes        []encodeShape
		pictures      []encodePicture
		connectors    []encodeConnector
		graphicFrames []encodeGraphicFrame
		groups        []encodeGroupShape
		order         []shapeTreeOrderEntry
	)
	for i := range dg.Children {
		child := &dg.Children[i]
		switch {
		case child.Shape != nil:
			shapes = append(shapes, newShape(*child.Shape))
			order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildSp, index: len(shapes) - 1})
		case child.Picture != nil:
			pictures = append(pictures, newPicture(*child.Picture))
			order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildPic, index: len(pictures) - 1})
		case child.Connector != nil:
			connectors = append(connectors, newConnector(*child.Connector))
			order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildCxnSp, index: len(connectors) - 1})
		case child.GraphicFrame != nil:
			graphicFrames = append(graphicFrames, newGraphicFrame(*child.GraphicFrame))
			order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildGraphicFrame, index: len(graphicFrames) - 1})
		case child.GroupShape != nil:
			group := newGroupShape(child.GroupShape)
			groups = append(groups, *group)
			order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildGroupShape, index: len(groups) - 1})
		}
	}

	return &encodeGroupShape{
		encodeShapeTree: encodeShapeTree{
			NonVisualGroupShapeProperties: newNonVisualGroupShapeProperties(dg.NonVisualGroupShapeProperties),
			GroupShapeProperties:          newGroupShapeProperties(dg.GroupShapeProperties),
			Shape:                         shapes,
			Picture:                       pictures,
			Connector:                     connectors,
			GraphicFrame:                  graphicFrames,
			GroupShape:                    groups,
			shapeOrder:                    order,
		},
	}
}

// newNonVisualProperties provides a function to convert the decode
// non-visual properties to the encode non-visual properties.
func newNonVisualProperties(dnvp *decodeNonVisualProperties) *encodeNonVisualProperties {
	if dnvp == nil {
		return nil
	}

	return &encodeNonVisualProperties{
		Ph:          dnvp.Ph,
		CustDataLst: dnvp.CustDataLst,
		ExtLst:      dnvp.ExtLst,
	}
}

// newCommonNonVisualProperties provides a function to convert the decode
// common non-visual properties to the common non-visual properties.
func newCommonNonVisualProperties(
	dcnvp *decodeCommonNonVisualProperties,
) *encodeCommonNonVisualProperties {
	if dcnvp == nil {
		return nil
	}

	cnvp := &encodeCommonNonVisualProperties{
		ID:      dcnvp.ID,
		Name:    dcnvp.Name,
		Descrip: dcnvp.Descrip,
		Hidden:  dcnvp.Hidden,
		Title:   dcnvp.Title,
	}

	if dcnvp.HyperlinkClick != nil {
		cnvp.HyperlinkClick = &encodeHyperlink{
			ID:      dcnvp.HyperlinkClick.ID,
			Action:  dcnvp.HyperlinkClick.Action,
			Tooltip: dcnvp.HyperlinkClick.Tooltip,
		}
	}

	if dcnvp.HyperlinkMouseOver != nil {
		cnvp.HyperlinkMouseOver = &encodeHyperlink{
			ID:      dcnvp.HyperlinkMouseOver.ID,
			Action:  dcnvp.HyperlinkMouseOver.Action,
			Tooltip: dcnvp.HyperlinkMouseOver.Tooltip,
		}
	}

	if dcnvp.ExtLst != nil {
		cnvp.ExtLst = &ExtLst{Content: dcnvp.ExtLst.Content}
	}

	return cnvp
}

// newNonVisualGroupShapeProperties provides a function to convert the decode
// non-visual group shape properties to the non-visual group shape properties.
func newNonVisualGroupShapeProperties(
	nvgsp *decodeNonVisualGroupShapeProperties,
) *encodeNonVisualGroupShapeProperties {
	if nvgsp == nil {
		return nil
	}

	return &encodeNonVisualGroupShapeProperties{
		CommonNonVisualProperties:           newCommonNonVisualProperties(nvgsp.CommonNonVisualProperties),
		CommonNonVisualGroupShapeProperties: nvgsp.CommonNonVisualGroupShapeProperties,
		NonVisualProperties:                 newNonVisualProperties(nvgsp.NonVisualProperties),
	}
}

// newXfrm provides a function to convert the decode transform to the
// transform.
func newXfrm(dx *Xfrm) *encodeXfrm {
	if dx == nil {
		return nil
	}

	return &encodeXfrm{
		Offset:       dx.Offset,
		Extents:      dx.Extents,
		ChildOffset:  dx.ChildOffset,
		ChildExtents: dx.ChildExtents,
		Rot:          dx.Rot,
		FlipH:        dx.FlipH,
		FlipV:        dx.FlipV,
	}
}

// newGroupShapeProperties provides a function to convert the decode group
// shape properties to the group shape properties.
func newGroupShapeProperties(c *decodeGroupShapeProperties) *encodeGroupShapeProperties {
	if c == nil {
		return nil
	}

	return &encodeGroupShapeProperties{
		Xfrm: newXfrm(c.Xfrm),
	}
}

// newPresetGeometry provides a function to convert the decode preset geometry
// to the preset geometry.
func newPresetGeometry(dpg *PresetGeometry) *encodePresetGeometry {
	if dpg == nil {
		return nil
	}

	return &encodePresetGeometry{
		Preset:          dpg.Preset,
		AdjustValueList: newAdjustValueList(dpg.AdjustValueList),
	}
}

// newAdjustValueList provides a function to convert the decode adjust value
// list to the adjust value list.
func newAdjustValueList(davl *AdjustValueList) *encodeAdjustValueList {
	if davl == nil {
		return nil
	}

	return &encodeAdjustValueList{
		AdjustValues: davl.AdjustValues,
	}
}

// newNormAutofit provides a function to convert the decode normal autofit to
// the normal autofit.
func newNormAutofit(dna *NormAutofit) *encodeNormAutofit {
	if dna == nil {
		return nil
	}

	return &encodeNormAutofit{
		FontScale:              dna.FontScale,
		LineSpacingReduction:   dna.LineSpacingReduction,
		SpacingBeforeReduction: dna.SpacingBeforeReduction,
		SpacingAfterReduction:  dna.SpacingAfterReduction,
		EastAsian:              dna.EastAsian,
	}
}

// newPresetTextWarp provides a function to convert the decode preset text
// warp to the preset text warp.
func newPresetTextWarp(dptw *PresetTextWarp) *encodePresetTextWarp {
	if dptw == nil {
		return nil
	}

	return &encodePresetTextWarp{
		Preset:          dptw.Preset,
		AdjustValueList: newAdjustValueList(dptw.AdjustValueList),
	}
}

// newSolidFill provides a function to convert the decode solid fill to the
// encode solid fill (the non-srgb color is preserved as-is).
func newSolidFill(dsf *SolidFill) *encodeSolidFill {
	if dsf == nil {
		return nil
	}

	sf := &encodeSolidFill{
		SolidRGBColor: dsf.SolidRGBColor,
	}
	if dsf.SolidRGBColor == nil && dsf.Raw != "" {
		sf.Raw = dsf.Raw
	}

	return sf
}

// newLine provides a function to convert the decode line to the line.
func newLine(dl *Line) *encodeLine {
	if dl == nil {
		return nil
	}

	return &encodeLine{
		Width:         dl.Width,
		Cap:           dl.Cap,
		Compound:      dl.Compound,
		Align:         dl.Align,
		NoFill:        dl.NoFill,
		SolidFill:     newSolidFill(dl.SolidFill),
		GradientFill:  dl.GradientFill,
		PatternedFill: dl.PatternedFill,
		GroupFill:     dl.GroupFill,
		PresetDash:    dl.PresetDash,
		CustDash:      dl.CustDash,
		Round:         dl.Round,
		Bevel:         dl.Bevel,
		Miter:         dl.Miter,
		HeadEnd:       dl.HeadEnd,
		TailEnd:       dl.TailEnd,
		ExtLst:        dl.ExtLst,
	}
}

// newRunProperties provides a function to convert the decode run properties
// to the run properties.
func newRunProperties(dr *RunProperties) *encodeRunProperties {
	if dr == nil {
		return nil
	}

	rp := &encodeRunProperties{
		Bold:               dr.Bold,
		Italic:             dr.Italic,
		Lang:               dr.Lang,
		Size:               dr.Size,
		Space:              dr.Space,
		Strike:             dr.Strike,
		Dirty:              dr.Dirty,
		Err:                dr.Err,
		Kumimoji:           dr.Kumimoji,
		Underline:          dr.Underline,
		Kern:               dr.Kern,
		Cap:                dr.Cap,
		Baseline:           dr.Baseline,
		NoProof:            dr.NoProof,
		SmtClean:           dr.SmtClean,
		Rtl:                dr.Rtl,
		NormalizeH:         dr.NormalizeH,
		Line:               newLine(dr.Line),
		NoFill:             dr.NoFill,
		GradientFill:       dr.GradientFill,
		BlipFill:           dr.BlipFill,
		PatternedFill:      dr.PatternedFill,
		GroupFill:          dr.GroupFill,
		EffectList:         dr.EffectList,
		EffectDag:          dr.EffectDag,
		Highlight:          dr.Highlight,
		UnderlineLineTx:    dr.UnderlineLineTx,
		UnderlineLine:      dr.UnderlineLine,
		UnderlineFillTx:    dr.UnderlineFillTx,
		UnderlineFill:      dr.UnderlineFill,
		Latin:              dr.Latin,
		EastAsian:          dr.EastAsian,
		ComplexScript:      dr.ComplexScript,
		Symbol:             dr.Symbol,
		HyperlinkClick:     newHyperlink(dr.HyperlinkClick),
		HyperlinkMouseOver: newHyperlink(dr.HyperlinkMouseOver),
		RightToLeft:        dr.RightToLeft,
		ExtLst:             dr.ExtLst,
	}

	if dr.SolidFill != nil {
		rp.SolidFill = newSolidFill(dr.SolidFill)
	}

	return rp
}

// newRuns provides a function to convert the decode runs to the runs.
func newRuns(r []Runs) []encodeRuns {
	runs := make([]encodeRuns, len(r))
	for i, run := range r {
		runs[i] = encodeRuns{
			RunProperties: newRunProperties(run.RunProperties),
			Text:          run.Text,
		}
	}

	return runs
}

// newBr provides a function to convert the decode line breaks to the line
// breaks.
func newBr(b []Br) []encodeBr {
	brs := make([]encodeBr, len(b))
	for i, br := range b {
		brs[i] = encodeBr{
			RunProperties: newRunProperties(br.RunProperties),
		}
	}

	return brs
}

// newField provides a function to convert the decode fields to the fields.
func newField(fld []Field) []encodeField {
	fields := make([]encodeField, len(fld))
	for i, f := range fld {
		fields[i] = encodeField{
			ID:            f.ID,
			Type:          f.Type,
			RunProperties: newRunProperties(f.RunProperties),
			Text:          f.Text,
		}
	}

	return fields
}

// newParagraphProperties provides a function to convert the decode paragraph
// properties to the paragraph properties.
func newParagraphProperties(dpp *ParagraphProperties) *encodeParagraphProperties {
	if dpp == nil {
		return nil
	}

	var lineSpacing *encodeLineSpacing
	if dpp.LineSpacing != nil {
		lineSpacing = &encodeLineSpacing{
			SpacingPercent: dpp.LineSpacing.SpacingPercent,
			SpacingPts:     dpp.LineSpacing.SpacingPts,
		}
	}

	newSpacingChange := func(dsc *SpacingChange) *encodeSpacingChange {
		if dsc == nil {
			return nil
		}

		return &encodeSpacingChange{
			SpacingPercent: dsc.SpacingPercent,
			SpacingPts:     dsc.SpacingPts,
		}
	}

	newBulletFont := func(dbf *BulletFont) *encodeBulletFont {
		if dbf == nil {
			return nil
		}

		return &encodeBulletFont{
			Typeface: dbf.Typeface,
		}
	}
	newBulletCharacter := func(dbc *BulletCharacter) *encodeBulletCharacter {
		if dbc == nil {
			return nil
		}

		return &encodeBulletCharacter{
			Char: dbc.Char,
		}
	}
	newBulletAutoNumber := func(dbn *BulletAutoNumber) *encodeBulletAutoNumber {
		if dbn == nil {
			return nil
		}

		return &encodeBulletAutoNumber{
			Type:    dbn.Type,
			StartAt: dbn.StartAt,
		}
	}
	newTabList := func(dtl *TabList) *encodeTabList {
		if dtl == nil {
			return nil
		}

		return &encodeTabList{
			Tabs: dtl.Tabs,
		}
	}

	return &encodeParagraphProperties{
		Indent:              dpp.Indent,
		Lvl:                 dpp.Lvl,
		MarL:                dpp.MarL,
		RTL:                 dpp.RTL,
		Align:               dpp.Align,
		DefTabSz:            dpp.DefTabSz,
		EaLnBrk:             dpp.EaLnBrk,
		FontAlgn:            dpp.FontAlgn,
		LatinLnBrk:          dpp.LatinLnBrk,
		HangPunct:           dpp.HangPunct,
		LineSpacing:         lineSpacing,
		SpacingBefore:       newSpacingChange(dpp.SpacingBefore),
		SpacingAfter:        newSpacingChange(dpp.SpacingAfter),
		BulletColorFromText: dpp.BulletColorFromText,
		BulletColor:         dpp.BulletColor,
		BulletSizeFromText:  dpp.BulletSizeFromText,
		BulletSizePercent:   dpp.BulletSizePercent,
		BulletSizePoints:    dpp.BulletSizePoints,
		BulletFontFromText:  dpp.BulletFontFromText,
		BulletFont:          newBulletFont(dpp.BulletFont),
		BulletNone:          dpp.BulletNone,
		BulletAutoNumber:    newBulletAutoNumber(dpp.BulletAutoNumber),
		BulletCharacter:     newBulletCharacter(dpp.BulletCharacter),
		BulletImage:         dpp.BulletImage,
		TabList:             newTabList(dpp.TabList),
		DefRunProperties:    newRunProperties(dpp.DefRunProperties),
		ExtLst:              dpp.ExtLst,
	}
}

// newTextStyles provides a function to convert the decode text styles of the
// slide master to the text styles part of the slide master part.
func newTextStyles(dts *TextStyles) *textStylesPart {
	if dts == nil {
		return nil
	}

	newTextStyle := func(dst *TextStyle) *textStyle {
		if dst == nil {
			return nil
		}

		return &textStyle{
			DefaultParagraphProperties: newParagraphProperties(dst.DefaultParagraphProperties),
			Lvl1:                       newParagraphProperties(dst.Lvl1),
			Lvl2:                       newParagraphProperties(dst.Lvl2),
			Lvl3:                       newParagraphProperties(dst.Lvl3),
			Lvl4:                       newParagraphProperties(dst.Lvl4),
			Lvl5:                       newParagraphProperties(dst.Lvl5),
			Lvl6:                       newParagraphProperties(dst.Lvl6),
			Lvl7:                       newParagraphProperties(dst.Lvl7),
			Lvl8:                       newParagraphProperties(dst.Lvl8),
			Lvl9:                       newParagraphProperties(dst.Lvl9),
		}
	}

	return &textStylesPart{
		TitleStyle: newTextStyle(dts.TitleStyle),
		BodyStyle:  newTextStyle(dts.BodyStyle),
		OtherStyle: newTextStyle(dts.OtherStyle),
	}
}

// newTextBody provides a function to convert the decode text body to the text
// body.
func newTextBody(dt *TextBody) *encodeTextBody {
	if dt == nil {
		return nil
	}

	paragraphs := make([]encodeParagraph, len(dt.Paragraph))
	for i, p := range dt.Paragraph {
		paragraphs[i] = encodeParagraph{
			ParagraphProperties:       newParagraphProperties(p.ParagraphProperties),
			Runs:                      newRuns(p.Runs),
			Breaks:                    newBr(p.Breaks),
			Field:                     newField(p.Field),
			EndParagraphRunProperties: newRunProperties(p.EndParagraphRunProperties),
			paragraphOrder:            p.paragraphOrder,
		}
	}

	var bodyProperties *encodeBodyProperties
	if dt.BodyProperties != nil {
		bodyProperties = &encodeBodyProperties{
			AnchorCtr:        dt.BodyProperties.AnchorCtr,
			Anchor:           dt.BodyProperties.Anchor,
			BIns:             dt.BodyProperties.BIns,
			LIns:             dt.BodyProperties.LIns,
			SpcFirstLastPara: dt.BodyProperties.SpcFirstLastPara,
			RIns:             dt.BodyProperties.RIns,
			Wrap:             dt.BodyProperties.Wrap,
			TIns:             dt.BodyProperties.TIns,
			Rot:              dt.BodyProperties.Rot,
			Vert:             dt.BodyProperties.Vert,
			NumCol:           dt.BodyProperties.NumCol,
			SpcCol:           dt.BodyProperties.SpcCol,
			RTL:              dt.BodyProperties.RTL,
			FontAlgn:         dt.BodyProperties.FontAlgn,
			Upright:          dt.BodyProperties.Upright,
			CompatLnSpc:      dt.BodyProperties.CompatLnSpc,
			ForceAA:          dt.BodyProperties.ForceAA,
			NlStop:           dt.BodyProperties.NlStop,
			PresetTextWarp:   newPresetTextWarp(dt.BodyProperties.PresetTextWarp),
			NormAutofit:      newNormAutofit(dt.BodyProperties.NormAutofit),
			SpAutoFit:        dt.BodyProperties.SpAutoFit,
			NoAutofit:        dt.BodyProperties.NoAutofit,
			Scene3D:          dt.BodyProperties.Scene3D,
			Shape3D:          dt.BodyProperties.Shape3D,
			FlatTx:           dt.BodyProperties.FlatTx,
			ExtLst:           dt.BodyProperties.ExtLst,
		}
	}

	return &encodeTextBody{
		BodyProperties: bodyProperties,
		ListStyle:      dt.ListStyle,
		Paragraph:      paragraphs,
	}
}

// newShapeProperties provides a function to convert the decode shape
// properties to the shape properties.
func newShapeProperties(dsp *ShapeProperties) *encodeShapeProperties {
	if dsp == nil {
		return nil
	}

	return &encodeShapeProperties{
		Xfrm:           newXfrm(dsp.Xfrm),
		CustomGeometry: dsp.CustomGeometry,
		PresetGeometry: newPresetGeometry(dsp.PresetGeometry),
		NoFill:         dsp.NoFill,
		SolidFill:      newSolidFill(dsp.SolidFill),
		GradientFill:   dsp.GradientFill,
		BlipFill:       dsp.BlipFill,
		PatternedFill:  dsp.PatternedFill,
		GroupFill:      dsp.GroupFill,
		Ln:             newLine(dsp.Ln),
		EffectList:     dsp.EffectList,
		EffectDag:      dsp.EffectDag,
		Scene3D:        dsp.Scene3D,
		Shape3D:        dsp.Shape3D,
		ExtLst:         dsp.ExtLst,
	}
}

// newNonVisualShapeProperties provides a function to convert the decode
// non-visual shape properties to the non-visual shape properties.
func newNonVisualShapeProperties(dnsp *decodeNonVisualShapeProperties) *encodeNonVisualShapeProperties {
	if dnsp == nil {
		return nil
	}

	var commonNonVisualShapeProperties *encodeCommonNonVisualShapeProperties
	if dnsp.CommonNonVisualShapeProperties != nil {
		commonNonVisualShapeProperties = &encodeCommonNonVisualShapeProperties{
			ShapeLocks: dnsp.CommonNonVisualShapeProperties.ShapeLocks,
			TxBox:      boolToXMLBool(dnsp.CommonNonVisualShapeProperties.TxBox),
		}
	}

	var nonVisualProperties *encodeNonVisualProperties
	if dnsp.NonVisualProperties != nil {
		nonVisualProperties = newNonVisualProperties(dnsp.NonVisualProperties)
	}

	return &encodeNonVisualShapeProperties{
		CommonNonVisualProperties:      newCommonNonVisualProperties(dnsp.CommonNonVisualProperties),
		CommonNonVisualShapeProperties: commonNonVisualShapeProperties,
		NonVisualProperties:            nonVisualProperties,
	}
}

// newShape provides a function to convert the decode shape to the shape.
func newShape(ds decodeShape) encodeShape {
	return encodeShape{
		NonVisualShapeProperties: newNonVisualShapeProperties(ds.NonVisualShapeProperties),
		ShapeProperties:          newShapeProperties(ds.ShapeProperties),
		Style:                    ds.Style,
		TextBody:                 newTextBody(ds.TextBody),
	}
}

// newPicture provides a function to convert the decode picture to the picture.
func newPicture(dp decodePicture) encodePicture {
	pic := encodePicture{}
	if dp.NonVisualPictureProperties != nil {
		pic.NonVisualPictureProperties = &encodeNonVisualPictureProperties{
			CommonNonVisualProperties:        newCommonNonVisualProperties(dp.NonVisualPictureProperties.CommonNonVisualProperties),
			CommonNonVisualPictureProperties: newCommonNonVisualPictureProperties(dp.NonVisualPictureProperties.CommonNonVisualPictureProperties),
			NonVisualProperties:              newNonVisualProperties(dp.NonVisualPictureProperties.NonVisualProperties),
		}
	}
	if dp.BlipFill != nil {
		pic.BlipFill = &BlipFill{}
		if dp.BlipFill.Blip != nil {
			pic.BlipFill.Blip = &Blip{
				Embed:       dp.BlipFill.Blip.Embed,
				AlphaModFix: dp.BlipFill.Blip.AlphaModFix,
			}
		}
		if dp.BlipFill.SrcRect != nil {
			pic.BlipFill.SrcRect = &SrcRect{
				Left:   dp.BlipFill.SrcRect.Left,
				Top:    dp.BlipFill.SrcRect.Top,
				Right:  dp.BlipFill.SrcRect.Right,
				Bottom: dp.BlipFill.SrcRect.Bottom,
			}
		}
		if dp.BlipFill.Stretch != nil && dp.BlipFill.Stretch.FillRect != nil {
			pic.BlipFill.Stretch = &Stretch{
				FillRect: dp.BlipFill.Stretch.FillRect,
			}
		}
	}
	pic.ShapeProperties = newShapeProperties(dp.ShapeProperties)
	return pic
}

// newCommonNonVisualPictureProperties provides a function to convert the
// decode common non-visual picture properties to the common non-visual
// picture properties.
func newCommonNonVisualPictureProperties(
	dc *decodeCommonNonVisualPictureProperties,
) *encodeCommonNonVisualPictureProperties {
	if dc == nil {
		return nil
	}

	cnvp := &encodeCommonNonVisualPictureProperties{
		PreferRelativeResize: dc.PreferRelativeResize,
	}

	if dc.PicLocks != nil {
		cnvp.PicLocks = &PicLocks{
			NoChangeAspect: dc.PicLocks.NoChangeAspect,
		}
	}

	return cnvp
}

// newSlideDataExtLst provides a function to convert the raw extension list
// of the common slide data to the extension list.
func newSlideDataExtLst(raw *innerXML) *ExtLst {
	if raw == nil {
		return nil
	}

	return &ExtLst{Content: raw.Content}
}

// newConnector provides a function to convert the decode connector to the
// connector.
func newConnector(dc decodeConnector) encodeConnector {
	conn := encodeConnector{}
	if dc.NonVisualConnectorProperties != nil {
		conn.NonVisualConnectorProperties = &encodeNonVisualConnectorProperties{
			CommonNonVisualProperties:          newCommonNonVisualProperties(dc.NonVisualConnectorProperties.CommonNonVisualProperties),
			CommonNonVisualConnectorProperties: dc.NonVisualConnectorProperties.CommonNonVisualConnectorProperties,
			NonVisualProperties:                newNonVisualProperties(dc.NonVisualConnectorProperties.NonVisualProperties),
		}
	}
	conn.ShapeProperties = newShapeProperties(dc.ShapeProperties)

	return conn
}

// newBG provides a function to convert the decode background to the
// background: the fills that are not the srgb color and the effects are
// preserved as-is (the raw content of the element).
func newBG(db *Background) *encodeBackground {
	if db == nil {
		return nil
	}

	var bgProps *encodeBGProperties
	if db.BGProperties != nil {
		bgProps = &encodeBGProperties{
			NoFill:        db.BGProperties.NoFill,
			SolidFill:     newSolidFill(db.BGProperties.SolidFill),
			GradientFill:  db.BGProperties.GradientFill,
			BlipFill:      db.BGProperties.BlipFill,
			PatternedFill: db.BGProperties.PatternedFill,
			GroupFill:     db.BGProperties.GroupFill,
			EffectList:    db.BGProperties.EffectList,
			EffectDag:     db.BGProperties.EffectDag,
			ExtLst:        db.BGProperties.ExtLst,
		}
	}

	return &encodeBackground{
		BGProperties: bgProps,
		BGRef:        db.BGRef,
	}
}

// toShape provides a function to convert the decode shape to the public
// shape: the shape properties and the text body of the decode shape are the
// public types already, they are returned as-is.
func toShape(d decodeShape) Shape {
	return Shape{
		NonVisualShapeProperties: toNonVisualShapeProperties(d.NonVisualShapeProperties),
		ShapeProperties:          d.ShapeProperties,
		Style:                    d.Style,
		TextBody:                 d.TextBody,
	}
}

// toNonVisualShapeProperties provides a function to convert the decode
// non-visual shape properties to the public non-visual shape properties.
func toNonVisualShapeProperties(d *decodeNonVisualShapeProperties) *NonVisualShapeProperties {
	if d == nil {
		return nil
	}

	var commonNonVisualShapeProperties *CommonNonVisualShapeProperties
	if d.CommonNonVisualShapeProperties != nil {
		commonNonVisualShapeProperties = &CommonNonVisualShapeProperties{
			TxBox:      boolToXMLBool(d.CommonNonVisualShapeProperties.TxBox),
			ShapeLocks: d.CommonNonVisualShapeProperties.ShapeLocks,
		}
	}

	return &NonVisualShapeProperties{
		CommonNonVisualProperties:      toCommonNonVisualProperties(d.CommonNonVisualProperties),
		CommonNonVisualShapeProperties: commonNonVisualShapeProperties,
		NonVisualProperties:            toNonVisualProperties(d.NonVisualProperties),
	}
}

// toCommonNonVisualProperties provides a function to convert the decode
// common non-visual properties to the public type.
func toCommonNonVisualProperties(d *decodeCommonNonVisualProperties) *CommonNonVisualProperties {
	if d == nil {
		return nil
	}

	return &CommonNonVisualProperties{
		ID:                 d.ID,
		Name:               d.Name,
		Descrip:            d.Descrip,
		Hidden:             d.Hidden,
		Title:              d.Title,
		HyperlinkClick:     d.HyperlinkClick,
		HyperlinkMouseOver: d.HyperlinkMouseOver,
		ExtLst:             newSlideDataExtLst(d.ExtLst),
	}
}

// toNonVisualProperties provides a function to convert the decode
// non-visual properties (the nvPr element) to the public type.
func toNonVisualProperties(d *decodeNonVisualProperties) *NonVisualProperties {
	if d == nil {
		return nil
	}

	return &NonVisualProperties{
		Ph:          d.Ph,
		CustDataLst: d.CustDataLst,
		ExtLst:      d.ExtLst,
	}
}

// toPicture provides a function to convert the decode picture to the public
// picture.
func toPicture(d decodePicture) Picture {
	pic := Picture{
		ShapeProperties: d.ShapeProperties,
	}
	if d.NonVisualPictureProperties != nil {
		pic.NonVisualPictureProperties = &NonVisualPictureProperties{
			CommonNonVisualProperties: toCommonNonVisualProperties(d.NonVisualPictureProperties.CommonNonVisualProperties),
			NonVisualProperties:       toNonVisualProperties(d.NonVisualPictureProperties.NonVisualProperties),
		}
		if d.NonVisualPictureProperties.CommonNonVisualPictureProperties != nil {
			c := d.NonVisualPictureProperties.CommonNonVisualPictureProperties
			pic.NonVisualPictureProperties.CommonNonVisualPictureProperties = &CommonNonVisualPictureProperties{
				PreferRelativeResize: c.PreferRelativeResize,
			}
			if c.PicLocks != nil {
				pic.NonVisualPictureProperties.CommonNonVisualPictureProperties.PicLocks = &PicLocks{
					NoChangeAspect: c.PicLocks.NoChangeAspect,
				}
			}
		}
	}
	if d.BlipFill != nil {
		pic.BlipFill = &BlipFill{}
		if d.BlipFill.Blip != nil {
			pic.BlipFill.Blip = &Blip{
				Embed:       d.BlipFill.Blip.Embed,
				AlphaModFix: d.BlipFill.Blip.AlphaModFix,
			}
		}
		if d.BlipFill.SrcRect != nil {
			pic.BlipFill.SrcRect = &SrcRect{
				Left:   d.BlipFill.SrcRect.Left,
				Top:    d.BlipFill.SrcRect.Top,
				Right:  d.BlipFill.SrcRect.Right,
				Bottom: d.BlipFill.SrcRect.Bottom,
			}
		}
		if d.BlipFill.Stretch != nil && d.BlipFill.Stretch.FillRect != nil {
			pic.BlipFill.Stretch = &Stretch{
				FillRect: d.BlipFill.Stretch.FillRect,
			}
		}
	}

	return pic
}

// toConnector provides a function to convert the decode connector to the
// public connector.
func toConnector(d decodeConnector) Connector {
	conn := Connector{
		ShapeProperties: d.ShapeProperties,
	}
	if d.NonVisualConnectorProperties != nil {
		conn.NonVisualConnectorProperties = &NonVisualConnectorProperties{
			CommonNonVisualProperties:          toCommonNonVisualProperties(d.NonVisualConnectorProperties.CommonNonVisualProperties),
			CommonNonVisualConnectorProperties: d.NonVisualConnectorProperties.CommonNonVisualConnectorProperties,
			NonVisualProperties:                toNonVisualProperties(d.NonVisualConnectorProperties.NonVisualProperties),
		}
	}

	return conn
}

// toGroupShape provides a function to convert the decode group shape to the
// public group shape (the children in the document order).
func toGroupShape(d *decodeGroupShape) *GroupShape {
	if d == nil {
		return nil
	}

	g := &GroupShape{
		NonVisualGroupShapeProperties: toNonVisualGroupShapeProperties(d.NonVisualGroupShapeProperties),
		GroupShapeProperties:          toGroupShapeProperties(d.GroupShapeProperties),
	}
	for i := range d.Children {
		child := &d.Children[i]
		switch {
		case child.Shape != nil:
			g.Shape = append(g.Shape, toShape(*child.Shape))
		case child.Picture != nil:
			g.Picture = append(g.Picture, toPicture(*child.Picture))
		case child.Connector != nil:
			g.Connector = append(g.Connector, toConnector(*child.Connector))
		case child.GraphicFrame != nil:
			g.GraphicFrame = append(g.GraphicFrame, toGraphicFrame(*child.GraphicFrame))
		case child.GroupShape != nil:
			if nested := toGroupShape(child.GroupShape); nested != nil {
				g.GroupShape = append(g.GroupShape, *nested)
			}
		}
	}

	return g
}

// toNonVisualGroupShapeProperties provides a function to convert the decode
// non-visual group shape properties to the public non-visual group shape
// properties.
func toNonVisualGroupShapeProperties(d *decodeNonVisualGroupShapeProperties) *NonVisualGroupShapeProperties {
	if d == nil {
		return nil
	}

	return &NonVisualGroupShapeProperties{
		CommonNonVisualProperties:           toCommonNonVisualProperties(d.CommonNonVisualProperties),
		CommonNonVisualGroupShapeProperties: d.CommonNonVisualGroupShapeProperties,
		NonVisualProperties:                 toNonVisualProperties(d.NonVisualProperties),
	}
}

// toGroupShapeProperties provides a function to convert the decode group
// shape properties to the public group shape properties: the transform is
// the public type already, it is returned as-is.
func toGroupShapeProperties(d *decodeGroupShapeProperties) *GroupShapeProperties {
	if d == nil {
		return nil
	}

	return &GroupShapeProperties{
		Xfrm: d.Xfrm,
	}
}

// toGraphicFrame provides a function to convert the decode graphic frame to
// the public graphic frame.
func toGraphicFrame(d decodeGraphicFrame) GraphicFrame {
	gf := GraphicFrame{
		Xfrm: d.Xfrm,
	}
	if d.NonVisualGraphicFrameProperties != nil {
		gf.NonVisualGraphicFrameProperties = &NonVisualGraphicFrameProperties{
			CommonNonVisualProperties:             toCommonNonVisualProperties(d.NonVisualGraphicFrameProperties.CommonNonVisualProperties),
			CommonNonVisualGraphicFrameProperties: d.NonVisualGraphicFrameProperties.CommonNonVisualGraphicFrameProperties,
			NonVisualProperties:                   d.NonVisualGraphicFrameProperties.NonVisualProperties,
		}
	}
	if d.Graphic != nil && d.Graphic.GraphicData != nil {
		gf.Graphic = &Graphic{
			GraphicData: toGraphicData(d.Graphic.GraphicData),
		}
	}

	return gf
}

// toGraphicData provides a function to convert the decode graphic data to
// the public graphic data (the table and the chart reference).
func toGraphicData(d *decodeGraphicData) *GraphicData {
	if d == nil {
		return nil
	}

	gd := &GraphicData{
		URI:           d.URI,
		RawContent:    d.RawContent,
		TableModified: d.TableModified,
	}
	if d.Table != nil {
		gd.TableData = toTableData(d.Table)
	}
	if d.Chart != nil {
		gd.ChartRef = &ChartRef{
			XMLNSC: NameSpaceDrawingMLChart.Value,
			XMLNSR: SourceRelationship.Value,
			ID:     d.Chart.ID,
		}
	}

	return gd
}

// toTableData provides a function to convert the decode table to the public
// table data: the text body of the cell is the public type already, it is
// returned as-is.
func toTableData(dt *decodeTable) *TableData {
	if dt == nil {
		return nil
	}

	td := &TableData{TableRows: make([]TableRow, len(dt.TableRows))}
	if dt.TableProperties != nil {
		td.TableProperties = &TableProperties{
			FirstRow:     dt.TableProperties.FirstRow,
			BandRow:      dt.TableProperties.BandRow,
			TableStyleID: dt.TableProperties.TableStyleID,
		}
	}
	if dt.TableGrid != nil {
		grid := &TableGrid{GridCols: make([]GridCol, len(dt.TableGrid.GridCols))}
		for i := range dt.TableGrid.GridCols {
			grid.GridCols[i] = GridCol{Width: dt.TableGrid.GridCols[i].Width}
		}
		td.TableGrid = grid
	}
	for i := range dt.TableRows {
		row := &dt.TableRows[i]
		td.TableRows[i] = TableRow{
			Height:     row.Height,
			TableCells: make([]TableCell, len(row.TableCells)),
		}
		for j := range row.TableCells {
			cell := &row.TableCells[j]
			td.TableRows[i].TableCells[j] = TableCell{
				GridSpan:            cell.GridSpan,
				RowSpan:             cell.RowSpan,
				HMerge:              cell.HMerge,
				VMerge:              cell.VMerge,
				TextBody:            cell.TextBody,
				TableCellProperties: cell.TableCellProperties,
			}
		}
	}

	return td
}

// slideWriter provides a function to save ppt/slides/slide%d.xml after
// serialize structure.
func (f *File) slideWriter() {
	var (
		arr    []byte
		buffer = bytes.NewBuffer(arr)
	)
	f.Slide.Range(func(p, slide interface{}) bool {
		if slide != nil {

			ds := slide.(*decodeSlide)

			// the shapes, the pictures, the connectors, the graphic frames
			// and the groups of the shape tree; the document order of the
			// children (the z-order) is recorded in the order of the shape
			// tree and is preserved on save
			var (
				shapes        []encodeShape
				pictures      []encodePicture
				connectors    []encodeConnector
				graphicFrames []encodeGraphicFrame
				groups        []encodeGroupShape
				order         []shapeTreeOrderEntry
			)
			for i := range ds.CommonSlideData.ShapeTree.Children {
				child := &ds.CommonSlideData.ShapeTree.Children[i]
				switch {
				case child.Shape != nil:
					shapes = append(shapes, newShape(*child.Shape))
					order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildSp, index: len(shapes) - 1})
				case child.Picture != nil:
					pictures = append(pictures, newPicture(*child.Picture))
					order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildPic, index: len(pictures) - 1})
				case child.Connector != nil:
					connectors = append(connectors, newConnector(*child.Connector))
					order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildCxnSp, index: len(connectors) - 1})
				case child.GraphicFrame != nil:
					graphicFrames = append(graphicFrames, newGraphicFrame(*child.GraphicFrame))
					order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildGraphicFrame, index: len(graphicFrames) - 1})
				case child.GroupShape != nil:
					group := newGroupShape(child.GroupShape)
					groups = append(groups, *group)
					order = append(order, shapeTreeOrderEntry{kind: shapeTreeChildGroupShape, index: len(groups) - 1})
				}
			}

			var altContent *alternateContent
			if ds.DecodeAlternateContent != nil {
				altContent = &alternateContent{
					Content: ds.DecodeAlternateContent.Content,
					XMLNSMC: SourceRelationshipCompatibility.Value,
				}
			}

			var clrMapOverride *encodeColorMapOverride
			if ds.ColorMapOverride != nil {
				clrMapOverride = &encodeColorMapOverride{
					MasterColorMapping: ds.ColorMapOverride.MasterClrMapping,
				}
			}

			transition := ds.Transition
			timing := ds.Timing

			output, _ := xml.Marshal(&encodeSlide{
				XMLName:  ds.XMLName,
				XMLNSA:   NameSpaceDrawingML.Value,
				XMLNSP:   NameSpacePresentationML.Value,
				XMLNSR:   SourceRelationship.Value,
				XMLNSP14: NameSpacePowerPointR14.Value,
				XMLNSP15: NameSpacePowerPointR15.Value,
				XMLNSMC:  SourceRelationshipCompatibility.Value,
				CommonSlideData: encodeSlideData{
					Name:       ds.CommonSlideData.Name,
					Background: newBG(ds.CommonSlideData.Background),
					ShapeTree: encodeShapeTree{
						NonVisualGroupShapeProperties: newNonVisualGroupShapeProperties(ds.CommonSlideData.ShapeTree.NonVisualGroupShapeProperties),
						GroupShapeProperties:          newGroupShapeProperties(ds.CommonSlideData.ShapeTree.GroupShapeProperties),
						Shape:                         shapes,
						Picture:                       pictures,
						Connector:                     connectors,
						GraphicFrame:                  graphicFrames,
						GroupShape:                    groups,
						shapeOrder:                    order,
					},
					CustDataLst: ds.CommonSlideData.CustDataLst,
					Controls:    ds.CommonSlideData.Controls,
					ExtLst:      newSlideDataExtLst(ds.CommonSlideData.ExtLst),
				},
				ColorMapOverride: clrMapOverride,
				Transition:       transition,
				Timing:           timing,
				AlternateContent: altContent,
				ExtLst:           newSlideDataExtLst(ds.ExtLst),
			})

			f.saveFileList(p.(string), f.replaceNameSpaceBytes(p.(string), output))
			_, ok := f.checked.Load(p.(string))
			if ok {
				f.Slide.Delete(p.(string))
				f.checked.Delete(p.(string))
			}
			buffer.Reset()
		}
		return true
	})
}

// notesSlideWriter provides a function to save ppt/notesSlides/notesSlide%d.xml
// after serialize structure.
func (f *File) notesSlideWriter() {
	f.NotesSlides.Range(func(path, notes interface{}) bool {
		if notes != nil {

			ns := notes.(*decodeNotesSlide)

			var altContent *alternateContent
			if ns.DecodeAlternateContent != nil {
				altContent = &alternateContent{
					Content: ns.DecodeAlternateContent.Content,
					XMLNSMC: SourceRelationshipCompatibility.Value,
				}
			}

			var clrMapOverride *encodeColorMapOverride
			if ns.ColorMapOverride != nil {
				clrMapOverride = &encodeColorMapOverride{
					MasterColorMapping: ns.ColorMapOverride.MasterClrMapping,
				}
			}

			shapes := make([]encodeShape, len(ns.CommonSlideData.ShapeTree.Shape))
			for i, shape := range ns.CommonSlideData.ShapeTree.Shape {
				shapes[i] = newShape(shape)
			}

			output, _ := xml.Marshal(&encodeNotesSlide{
				XMLName: ns.XMLName,
				XMLNSA:  NameSpaceDrawingML.Value,
				XMLNSP:  NameSpacePresentationML.Value,
				XMLNSR:  SourceRelationship.Value,
				CommonSlideData: encodeNotesSlideData{
					ShapeTree: encodeNotesShapeTree{
						NonVisualGroupShapeProperties: newNonVisualGroupShapeProperties(ns.CommonSlideData.ShapeTree.NonVisualGroupShapeProperties),
						GroupShapeProperties:          newGroupShapeProperties(ns.CommonSlideData.ShapeTree.GroupShapeProperties),
						Shape:                         shapes,
					},
				},
				ColorMapOverride: clrMapOverride,
				AlternateContent: altContent,
			})

			f.saveFileList(path.(string), f.replaceNameSpaceBytes(path.(string), output))
			_, ok := f.checked.Load(path.(string))
			if ok {
				f.NotesSlides.Delete(path.(string))
				f.checked.Delete(path.(string))
			}
		}
		return true
	})
}
