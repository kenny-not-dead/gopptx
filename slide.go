// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path/filepath"
	"strconv"
	"strings"
)

// NewSlide provides the function to create a new slide and
// returns the index of the slide in the presentation after it appended.
func (f *File) NewSlide() (int, error) {
	presentation, err := f.presentationReader()
	if err != nil {
		return -1, err
	}

	f.SlideCount++

	slideID := defaultXMLSlideID

	for _, s := range presentation.Slides.Slide {
		if s.SlideID >= slideID {
			slideID = s.SlideID + 1
		}
	}

	nextFileIndex := len(presentation.Slides.Slide) + 1
	fileName := "slide" + strconv.Itoa(nextFileIndex)

	// Update [Content_Types].xml
	_ = f.setContentTypes("/ppt/slides/_rels/"+fileName+".xml.rels", ContentTypeRelationships)
	_ = f.setContentTypes("/ppt/slides/"+fileName+".xml", ContentTypeSlideML)

	// Update presentation.xml.rels
	rID := f.addRels(f.getPresentationRelsPath(), SourceRelationshipSlide, fmt.Sprintf("slides/%s.xml", fileName), "")

	// Create new slide /ppt/slides/slide%d.xml and slide rels /ppt/slides/_rels/slide%d.xml.rels
	_ = f.setSlide(nextFileIndex, slideID)

	// the new slide gets the slide number placeholder when the slide
	// numbers are explicitly enabled (the new slide of PowerPoint inherits
	// the placeholder from the layout, the number is shown when the sldNum
	// flag of the slide master is enabled)
	if f.slideNumbersExplicitlyEnabled() {
		if err := f.ensureSlideSlideNumber(slideID); err != nil {
			return -1, err
		}
	}

	// Update presentation.xml
	f.setPresentation(slideID, rID)

	return slideID, nil
}

// setContentTypes provides a function to read and update property of contents
// type of the presentation.
func (f *File) setContentTypes(partName, contentType string) error {
	content, err := f.contentTypesReader()
	if err != nil {
		return err
	}
	content.mu.Lock()
	defer content.mu.Unlock()
	content.Overrides = append(content.Overrides, contentTypeOverride{
		PartName:    partName,
		ContentType: contentType,
	})
	return err
}

// contentTypesReader provides a function to get the pointer to the
// [Content_Types].xml structure after deserialization.
func (f *File) contentTypesReader() (*contentTypes, error) {
	if f.ContentTypes == nil {
		f.ContentTypes = new(contentTypes)
		f.ContentTypes.mu.Lock()
		defer f.ContentTypes.mu.Unlock()
		if err := f.xmlNewDecoder(bytes.NewReader(namespaceStrictToTransitional(f.readXML(defaultXMLPathContentTypes)))).
			Decode(f.ContentTypes); err != nil && err != io.EOF {
			return f.ContentTypes, err
		}
		// remember the default extensions declared in the origin content
		// types part, the library must not remove them on image deletion
		f.originalContentTypeExtensions = make([]string, 0, len(f.ContentTypes.Defaults))
		for _, d := range f.ContentTypes.Defaults {
			f.originalContentTypeExtensions = append(f.originalContentTypeExtensions, d.Extension)
		}
	}
	return f.ContentTypes, nil
}

// setSlide provides a function to update slide property by given index.
func (f *File) setSlide(index int, id int) error {
	slideXMLPath := "ppt/slides/slide" + strconv.Itoa(index) + ".xml"
	f.slideMap[id] = slideXMLPath

	slide := decodeSlide{}
	err := xml.Unmarshal([]byte(xml.Header+TemplateSlide), &slide)
	if err != nil {
		return err
	}

	f.Slide.Store(slideXMLPath, &slide)
	// capture the origin root element attributes of the slide template, so
	// the new slide keeps the template namespaces on save
	f.xmlAttr.Store(slideXMLPath, getRootElement(f.xmlNewDecoder(bytes.NewReader([]byte(TemplateSlide)))))

	relsSlideXMLPath := "ppt/slides/_rels/slide" + strconv.Itoa(index) + ".xml.rels"
	f.Pkg.Store(relsSlideXMLPath, []byte(xml.Header+TemplateSlideRels))

	return nil
}

// getSlideMap provides a function to get slide name and XML file path map
// of the presentation.
func (f *File) getSlideMap() (map[int]string, error) {
	maps := map[int]string{}
	presentation, err := f.presentationReader()
	if err != nil {
		return nil, err
	}
	rels, err := f.relsReader(f.getPresentationRelsPath())
	if err != nil {
		return nil, err
	}
	if rels == nil {
		return maps, nil
	}
	for _, slide := range presentation.Slides.Slide {
		for _, rel := range rels.Relationships {
			if rel.ID == slide.RelationshipID {
				slideXMLPath := f.getSlidePath(rel.Target)
				if _, ok := f.Pkg.Load(slideXMLPath); ok {
					maps[slide.SlideID] = slideXMLPath
				}
				if _, ok := f.tempFiles.Load(slideXMLPath); ok {
					maps[slide.SlideID] = slideXMLPath
				}
				// the slide that is created by NewSlide and not saved yet:
				// the part of the slide is in the in-memory store only
				if _, ok := f.Slide.Load(slideXMLPath); ok {
					maps[slide.SlideID] = slideXMLPath
				}
			}
		}
	}

	return maps, nil
}

// relsReader provides a function to get the pointer to the structure
// after deserialization of relationships parts.
func (f *File) relsReader(path string) (*relationships, error) {
	rels, _ := f.Relationships.Load(path)
	if rels == nil {
		if _, ok := f.Pkg.Load(path); ok {
			c := relationships{}
			if err := f.xmlNewDecoder(bytes.NewReader(namespaceStrictToTransitional(f.readXML(path)))).
				Decode(&c); err != nil && err != io.EOF {
				return nil, err
			}
			f.Relationships.Store(path, &c)
		}
	}
	if rels, _ = f.Relationships.Load(path); rels != nil {
		return rels.(*relationships), nil
	}
	return nil, nil
}

// getSlidePath construct a target XML as ppt/slides/slide%d by split
// path, compatible with different types of relative paths in
// presentation.xml.rels, for example: slides/slide%d.xml
// and /ppt/slides/slide%d.xml
func (f *File) getSlidePath(relTarget string) (path string) {
	path = filepath.ToSlash(strings.TrimPrefix(
		strings.ReplaceAll(filepath.Clean(fmt.Sprintf("%s/%s", filepath.Dir(f.getPresentationPath()), relTarget)), "\\", "/"), "/"))
	if strings.HasPrefix(relTarget, "/") {
		path = filepath.ToSlash(strings.TrimPrefix(strings.ReplaceAll(filepath.Clean(relTarget), "\\", "/"), "/"))
	}
	return path
}

// getSlideXMLPath provides a function to get XML file path by given slide id.
func (f *File) getSlideXMLPath(id int) (string, bool) {
	path, ok := f.slideMap[id]
	return path, ok
}

// slideIDByPart provides a function to get the slide id by the part path of
// the slide, or 0 when the slide is not found.
func (f *File) slideIDByPart(path string) int {
	for id, p := range f.slideMap {
		if p == path {
			return id
		}
	}

	return 0
}

// GetShapes provides a function to get shapes by given slide id, in the
// document order. The shapes are returned by value: edits of the returned
// slice do not affect the slide, use the SetShape* methods to change a shape.
func (f *File) GetShapes(slideID int) ([]decodeShape, error) {
	var shapes []decodeShape
	slide, err := f.slideReader(slideID)
	if err != nil {
		return shapes, err
	}

	return slide.getShapes(), err
}

// getShapes returns the shapes of the slide, in the document order.
func (ds *decodeSlide) getShapes() []decodeShape {
	return ds.CommonSlideData.shapes()
}

// SetShapeTextBody provides a function to set shape text body by given shape id.
func (f *File) SetShapeTextBody(slideID int, shapeID int, textBody DecodeTextBody) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}

		shape.TextBody = &textBody

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// newTextRunParagraph provides a function to build the paragraph from the
// text runs: the runs (a:r), the line breaks (a:br) and the fields (a:fld)
// are placed in the order of the text runs, and the document order of the
// children of the paragraph is recorded, the same order the text runs are
// returned by the method GetShapeTextRuns.
func newTextRunParagraph(textRuns []TextRun) DecodeParagraph {
	var paragraph DecodeParagraph
	for _, textRun := range textRuns {
		var entry paragraphOrderEntry
		switch textRun.Kind {
		case TextRunText:
			paragraph.Runs = append(paragraph.Runs, textRun.Run)
			entry = paragraphOrderEntry{kind: paragraphOrderRun, index: len(paragraph.Runs) - 1}
		case TextRunBreak:
			paragraph.Breaks = append(paragraph.Breaks, textRun.Break)
			entry = paragraphOrderEntry{kind: paragraphOrderBr, index: len(paragraph.Breaks) - 1}
		case TextRunField:
			paragraph.Field = append(paragraph.Field, textRun.Field)
			entry = paragraphOrderEntry{kind: paragraphOrderField, index: len(paragraph.Field) - 1}
		}
		paragraph.paragraphOrder = append(paragraph.paragraphOrder, entry)
	}

	return paragraph
}

// newSetShapeTextParagraph provides a function to build the paragraph of the
// set shape text: the text is set as a single paragraph with one run per
// line and a line break (a:br) between the lines, without the run properties
// (the text inherits the formatting of the shape), the runs and the line
// breaks are interleaved in the document order.
func newSetShapeTextParagraph(text string) DecodeParagraph {
	lines := strings.Split(text, "\n")
	textRuns := make([]TextRun, 0, 2*len(lines)-1)
	for i, line := range lines {
		if i > 0 {
			textRuns = append(textRuns, TextRun{Kind: TextRunBreak, Break: DecodeBr{}})
		}
		textRuns = append(textRuns, TextRun{Kind: TextRunText, Run: DecodeRuns{Text: line}})
	}

	return newTextRunParagraph(textRuns)
}

// SetShapeText provides a function to set the text of the shape by the given
// shape id, replacing the paragraph of the text body of the shape: the text
// is set as a single paragraph with one run per line and a line break
// (a:br) between the lines, without the run properties (the text inherits
// the formatting of the shape). The body properties of the current text body
// are kept.
//
//	f.SetShapeText(256, 8, "Line 1\nLine 2")
func (f *File) SetShapeText(slideID int, shapeID int, text string) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	paragraph := newSetShapeTextParagraph(text)

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.TextBody == nil {
			shape.TextBody = &DecodeTextBody{
				BodyProperties: &DecodeBodyProperties{},
				ListStyle:      &struct{}{},
			}
		}
		shape.TextBody.Paragraph = []DecodeParagraph{paragraph}

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// SetShapeTextRuns provides a function to set the text of the shape by the
// given shape id, replacing the paragraphs of the text body of the shape:
// each paragraph is the text runs (the runs a:r, the line breaks a:br and
// the fields a:fld) in the order of the paragraph, the same model the
// method GetShapeTextRuns returns: the position of the line break (between
// which runs) is the index of the break in the paragraph, and the run
// properties (the formatting) of each element are set on it. The body
// properties and the list style of the current text body are kept. Note
// that the paragraph properties (a:pPr) and the end paragraph run
// properties (a:endParaRPr) are not part of the model and are not kept:
// use the method SetShapeTextParagraphs when they must be preserved.
//
//	f.SetShapeTextRuns(256, 8, [][]TextRun{
//		{
//			{Kind: TextRunText, Run: DecodeRuns{Text: "Line 1"}},
//			{Kind: TextRunBreak, Break: DecodeBr{}},
//			{Kind: TextRunText, Run: DecodeRuns{Text: "Line 2"}},
//		},
//	})
func (f *File) SetShapeTextRuns(slideID int, shapeID int, paragraphs [][]TextRun) error {
	for i := range paragraphs {
		if err := checkTextRuns(paragraphs[i]); err != nil {
			return fmt.Errorf("%w (the paragraph %d)", err, i)
		}
	}

	paras := make([]DecodeParagraph, 0, len(paragraphs))
	for _, textRuns := range paragraphs {
		paras = append(paras, newTextRunParagraph(textRuns))
	}

	return f.setShapeParagraphs(slideID, shapeID, paras)
}

// checkTextRuns provides a function to check the kind of each text run:
// the kind must be one of the kinds of the children of the paragraph (the
// run TextRunText, the line break TextRunBreak or the field TextRunField).
func checkTextRuns(textRuns []TextRun) error {
	for _, textRun := range textRuns {
		if textRun.Kind != TextRunText &&
			textRun.Kind != TextRunBreak &&
			textRun.Kind != TextRunField {
			return fmt.Errorf("%w: the kind %d is invalid", ErrTextRunKindInvalid, textRun.Kind)
		}
	}

	return nil
}

// setShapeParagraphs provides a function to replace the paragraphs of the
// text body of the shape by the given shape id with the given paragraphs,
// keeping the body properties and the list style of the current text body
// (the text body is created with the empty body properties and the list
// style when the shape has no text body).
func (f *File) setShapeParagraphs(slideID int, shapeID int, paragraphs []DecodeParagraph) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.TextBody == nil {
			shape.TextBody = &DecodeTextBody{
				BodyProperties: &DecodeBodyProperties{},
				ListStyle:      &struct{}{},
			}
		}
		shape.TextBody.Paragraph = paragraphs

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// TextParagraph is a paragraph of the text body of the shape: the paragraph
// properties (a:pPr), the text runs (the runs a:r, the line breaks a:br and
// the fields a:fld) in the document order of the paragraph, and the end
// paragraph run properties (a:endParaRPr). It is the model the methods
// GetShapeTextParagraphs and SetShapeTextParagraphs exchange: the text body
// of the shape can be read, modified (for example, a run can be appended to
// the paragraph) and set back without losing the paragraph properties, the
// same way GetShapeTextRuns and SetShapeTextRuns exchange the text runs of
// the paragraph.
type TextParagraph struct {
	// Properties is the paragraph properties (a:pPr) element of the
	// paragraph: the alignment, the level, the bullets, the line spacing
	// and so on. It is nil when the paragraph has no paragraph properties.
	Properties *DecodeParagraphProperties
	// Runs is the text runs of the paragraph (the runs a:r, the line
	// breaks a:br and the fields a:fld) in the document order of the
	// paragraph: the position of the line break (between which runs) is
	// the index of the break in the slice.
	Runs []TextRun
	// EndParagraphRunProperties is the end paragraph run properties
	// (a:endParaRPr) element of the paragraph. It is nil when the
	// paragraph has no end paragraph run properties.
	EndParagraphRunProperties *DecodeRunProperties
}

// GetShapeTextParagraphs provides a function to get the paragraphs of the
// text body of the shape by the given slide id and the shape id: each
// paragraph is the paragraph properties (a:pPr), the text runs (the runs
// a:r, the line breaks a:br and the fields a:fld) in the document order of
// the paragraph, and the end paragraph run properties (a:endParaRPr). It
// returns an empty slice when the shape has no text body.
//
//	paras, err := f.GetShapeTextParagraphs(256, 8)
func (f *File) GetShapeTextParagraphs(slideID int, shapeID int) ([]TextParagraph, error) {
	var paragraphs []TextParagraph
	slide, err := f.slideReader(slideID)
	if err != nil {
		return paragraphs, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}

		if shape.TextBody != nil {
			paragraphs = make([]TextParagraph, 0, len(shape.TextBody.Paragraph))
			for j := range shape.TextBody.Paragraph {
				para := &shape.TextBody.Paragraph[j]
				paragraphs = append(paragraphs, TextParagraph{
					Properties:                para.ParagraphProperties,
					Runs:                      para.TextRuns(),
					EndParagraphRunProperties: para.EndParagraphRunProperties,
				})
			}
		}

		return paragraphs, nil
	}

	return nil, ErrShapeNotExist{shapeID}
}

// SetShapeTextParagraphs provides a function to set the text of the shape
// by the given shape id, replacing the paragraphs of the text body of the
// shape: each paragraph is the paragraph properties (a:pPr), the text runs
// (the runs a:r, the line breaks a:br and the fields a:fld) in the order of
// the paragraph, and the end paragraph run properties (a:endParaRPr), the
// same model the method GetShapeTextParagraphs returns. The body properties
// and the list style of the current text body are kept.
//
//	f.SetShapeTextParagraphs(256, 8, []TextParagraph{{
//		Runs: []TextRun{{Kind: TextRunText, Run: DecodeRuns{Text: "Line 1"}}},
//	}})
func (f *File) SetShapeTextParagraphs(slideID int, shapeID int, paragraphs []TextParagraph) error {
	for i := range paragraphs {
		if err := checkTextRuns(paragraphs[i].Runs); err != nil {
			return fmt.Errorf("%w (the paragraph %d)", err, i)
		}
	}

	paras := make([]DecodeParagraph, 0, len(paragraphs))
	for i := range paragraphs {
		tp := &paragraphs[i]
		para := newTextRunParagraph(tp.Runs)
		para.ParagraphProperties = tp.Properties
		para.EndParagraphRunProperties = tp.EndParagraphRunProperties
		paras = append(paras, para)
	}

	return f.setShapeParagraphs(slideID, shapeID, paras)
}

// AppendShapeTextRuns provides a function to append the text runs to the
// last paragraph of the text body of the shape by the given shape id: the
// runs (a:r), the line breaks (a:br) and the fields (a:fld) are appended in
// the given order after the existing children of the paragraph, and the
// paragraph properties (a:pPr) and the end paragraph run properties
// (a:endParaRPr) of the paragraph are kept. The text body is created with
// the empty body properties and the list style when the shape has no text
// body, and the empty paragraph is created when the text body has no
// paragraphs.
//
//	f.AppendShapeTextRuns(256, 8, []TextRun{
//		{Kind: TextRunText, Run: DecodeRuns{Text: " more"}},
//	})
func (f *File) AppendShapeTextRuns(slideID int, shapeID int, textRuns []TextRun) error {
	if err := checkTextRuns(textRuns); err != nil {
		return err
	}

	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.TextBody == nil {
			shape.TextBody = &DecodeTextBody{
				BodyProperties: &DecodeBodyProperties{},
				ListStyle:      &struct{}{},
			}
		}
		if len(shape.TextBody.Paragraph) == 0 {
			shape.TextBody.Paragraph = []DecodeParagraph{{}}
		}
		paragraph := &shape.TextBody.Paragraph[len(shape.TextBody.Paragraph)-1]

		// the document order of the existing children (the recorded order,
		// or the block order when it is not recorded) is recorded before
		// the appended children are added to the paragraph
		seed := paragraph.paragraphOrderEntries()

		order := make([]paragraphOrderEntry, 0, len(textRuns))
		for _, textRun := range textRuns {
			switch textRun.Kind {
			case TextRunText:
				paragraph.Runs = append(paragraph.Runs, textRun.Run)
				order = append(order, paragraphOrderEntry{kind: paragraphOrderRun, index: len(paragraph.Runs) - 1})
			case TextRunBreak:
				paragraph.Breaks = append(paragraph.Breaks, textRun.Break)
				order = append(order, paragraphOrderEntry{kind: paragraphOrderBr, index: len(paragraph.Breaks) - 1})
			case TextRunField:
				paragraph.Field = append(paragraph.Field, textRun.Field)
				order = append(order, paragraphOrderEntry{kind: paragraphOrderField, index: len(paragraph.Field) - 1})
			}
		}
		// the appended children are after the existing children of the
		// paragraph
		paragraph.paragraphOrder = append(seed, order...)

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// GetShapeText provides a function to get the text of the shape by the given
// slide id and the shape id, as a flat string: the runs of the paragraph
// are joined without the separator, the line break (a:br) of the paragraph
// and the boundary between the paragraphs are the line break ("\n"), and
// the field (a:fld, for example the slide number field) is the cached value
// of the field. The formatting of the runs does not affect the text: it is
// kept in the run properties (see GetShapeTextRuns).
//
//	f.GetShapeText(256, 8) // "Line 1\nLine 2"
func (f *File) GetShapeText(slideID int, shapeID int) (string, error) {
	runs, err := f.GetShapeTextRuns(slideID, shapeID)
	if err != nil {
		return "", err
	}

	var sb strings.Builder
	for i, paragraph := range runs {
		if i > 0 {
			sb.WriteString("\n")
		}
		for _, run := range paragraph {
			switch run.Kind {
			case TextRunText:
				sb.WriteString(run.Run.Text)
			case TextRunBreak:
				sb.WriteString("\n")
			case TextRunField:
				sb.WriteString(run.Field.Text)
			}
		}
	}

	return sb.String(), nil
}

// GetShapeTextRuns provides a function to get the text runs of the shape by
// the given slide id and the shape id, with the formatting of each run: the
// paragraphs of the text body of the shape, each paragraph is the text runs
// (the runs a:r, the line breaks a:br and the fields a:fld) in the document
// order of the paragraph. The position of the line break (between which
// runs) is the index of the break in the text runs of the paragraph. It
// returns an empty slice when the shape has no text body.
//
//	runs, err := f.GetShapeTextRuns(256, 8)
//	// runs[0] = the first paragraph: [run "Line 1", break, run "Line 2"]
func (f *File) GetShapeTextRuns(slideID int, shapeID int) ([][]TextRun, error) {
	var runs [][]TextRun
	slide, err := f.slideReader(slideID)
	if err != nil {
		return runs, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}

		if shape.TextBody != nil {
			runs = make([][]TextRun, 0, len(shape.TextBody.Paragraph))
			for j := range shape.TextBody.Paragraph {
				runs = append(runs, shape.TextBody.Paragraph[j].TextRuns())
			}
		}

		return runs, nil
	}

	return nil, ErrShapeNotExist{shapeID}
}

// SetSlideBackground provides a function to set the slide background by given
// slide id, replacing the current background of the slide.
func (f *File) SetSlideBackground(slideID int, background DecodeBackground) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	slide.CommonSlideData.Background = &background

	return nil
}

// GetSlideBackground provides a function to get the slide background by given
// slide id. It returns nil when the slide has no explicit background and
// inherits it from the slide layout or the slide master.
func (f *File) GetSlideBackground(slideID int) (*DecodeBackground, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	return slide.CommonSlideData.Background, nil
}

// DeleteSlideBackground provides a function to delete the slide background by
// given slide id, so the slide inherits the background from the slide layout
// or the slide master.
func (f *File) DeleteSlideBackground(slideID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	slide.CommonSlideData.Background = nil

	return nil
}

// SetShapeFill provides a function to set the solid fill of the shape by
// given shape id, replacing the current fill of the shape.
func (f *File) SetShapeFill(slideID int, shapeID int, fill DecodeSolidFill) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			shape.ShapeProperties = &DecodeShapeProperties{}
		}
		shape.ShapeProperties.NoFill = nil
		shape.ShapeProperties.SolidFill = &fill

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// GetShapeFill provides a function to get the solid fill of the shape by
// given shape id. It returns nil when the shape has no solid fill.
func (f *File) GetShapeFill(slideID int, shapeID int) (*DecodeSolidFill, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			return nil, nil
		}

		return shape.ShapeProperties.SolidFill, nil
	}

	return nil, ErrShapeNotExist{shapeID}
}

// DeleteShapeFill provides a function to delete the fill of the shape by
// given shape id, setting the noFill property of the shape instead.
func (f *File) DeleteShapeFill(slideID int, shapeID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			shape.ShapeProperties = &DecodeShapeProperties{}
		}
		shape.ShapeProperties.NoFill = &NoFill{}
		shape.ShapeProperties.SolidFill = nil

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// SetShapeLine provides a function to set the line (a:ln) of the shape by
// given shape id, replacing the current line of the shape.
func (f *File) SetShapeLine(slideID int, shapeID int, line DecodeLine) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			shape.ShapeProperties = &DecodeShapeProperties{}
		}
		shape.ShapeProperties.Ln = &line

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// GetShapeLine provides a function to get the line (a:ln) of the shape by
// given shape id. It returns nil when the shape has no line.
func (f *File) GetShapeLine(slideID int, shapeID int) (*DecodeLine, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			return nil, nil
		}

		return shape.ShapeProperties.Ln, nil
	}

	return nil, ErrShapeNotExist{shapeID}
}

// DeleteShapeLine provides a function to delete the line (a:ln) of the
// shape by given shape id.
func (f *File) DeleteShapeLine(slideID int, shapeID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			return nil
		}
		shape.ShapeProperties.Ln = nil

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// SetShapeXfrm provides a function to set the position and the size
// (a:xfrm) of the shape by given slide id and shape id.
func (f *File) SetShapeXfrm(slideID int, shapeID int, xfrm DecodeXfrm) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		shape := slide.CommonSlideData.ShapeTree.Children[i].Shape
		if shape == nil ||
			shape.NonVisualShapeProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties == nil ||
			shape.NonVisualShapeProperties.CommonNonVisualProperties.ID != shapeID {
			continue
		}
		if shape.ShapeProperties == nil {
			shape.ShapeProperties = &DecodeShapeProperties{}
		}
		shape.ShapeProperties.Xfrm = &xfrm

		return nil
	}

	return ErrShapeNotExist{shapeID}
}

// ShapeOrder is a single entry of the order (the z-order) of the children
// of the slide shape tree: the kind of the child and its id (the id
// attribute of the p:cNvPr element of the child).
type ShapeOrder struct {
	Kind string
	ID   int
}

// The kinds of the children of the slide shape tree, the local names of
// the elements in the slide XML.
const (
	// ShapeOrderSp is the kind of the p:sp child of the shape tree.
	ShapeOrderSp = "sp"
	// ShapeOrderPic is the kind of the p:pic child of the shape tree.
	ShapeOrderPic = "pic"
	// ShapeOrderCxnSp is the kind of the p:cxnSp child of the shape tree.
	ShapeOrderCxnSp = "cxnSp"
	// ShapeOrderGraphicFrame is the kind of the p:graphicFrame child of the
	// shape tree (the table, the chart).
	ShapeOrderGraphicFrame = "graphicFrame"
	// ShapeOrderGrpSp is the kind of the p:grpSp child of the shape tree
	// (the group shape).
	ShapeOrderGrpSp = "grpSp"
)

// GetShapeOrder provides a function to get the order (the z-order) of the
// children of the shape tree of the slide by given slide id.
func (f *File) GetShapeOrder(slideID int) ([]ShapeOrder, error) {
	var shapeOrder []ShapeOrder
	slide, err := f.slideReader(slideID)
	if err != nil {
		return shapeOrder, err
	}

	return slide.CommonSlideData.shapeTreeOrder(), nil
}

// SetShapeOrder provides a function to set the order (the z-order) of the
// children of the shape tree of the slide by given slide id: the given
// order must contain every child of the shape tree of the slide exactly
// once.
func (f *File) SetShapeOrder(slideID int, shapeOrder []ShapeOrder) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	return slide.CommonSlideData.reorderShapeTree(shapeOrder)
}

// MoveShape moves the shape to a specified position in the shape tree of
// the slide: the shape with the given source id is moved before the shape
// with the given target id (the same way MoveSheet of the excelize library
// moves the sheet before the target sheet).
func (f *File) MoveShape(slideID int, sourceID, targetID int) error {
	shapeOrder, err := f.GetShapeOrder(slideID)
	if err != nil {
		return err
	}
	moved, err := moveShapeOrderEntry(shapeOrder, sourceID, targetID)
	if err != nil {
		return err
	}

	return f.SetShapeOrder(slideID, moved)
}

// shapeOrderOf returns the order entry (the kind and the id) of the child
// of the shape tree. It returns false when the child has no common non-
// visual properties (the cNvPr element is absent in the slide XML).
func shapeOrderOf(child *decodeShapeTreeChild) (ShapeOrder, bool) {
	switch {
	case child.Shape != nil:
		if child.Shape.NonVisualShapeProperties == nil ||
			child.Shape.NonVisualShapeProperties.CommonNonVisualProperties == nil {
			return ShapeOrder{}, false
		}

		return ShapeOrder{
			Kind: ShapeOrderSp,
			ID:   child.Shape.NonVisualShapeProperties.CommonNonVisualProperties.ID,
		}, true
	case child.Picture != nil:
		if child.Picture.NonVisualPictureProperties == nil ||
			child.Picture.NonVisualPictureProperties.CommonNonVisualProperties == nil {
			return ShapeOrder{}, false
		}

		return ShapeOrder{
			Kind: ShapeOrderPic,
			ID:   child.Picture.NonVisualPictureProperties.CommonNonVisualProperties.ID,
		}, true
	case child.Connector != nil:
		if child.Connector.NonVisualConnectorProperties == nil ||
			child.Connector.NonVisualConnectorProperties.CommonNonVisualProperties == nil {
			return ShapeOrder{}, false
		}

		return ShapeOrder{
			Kind: ShapeOrderCxnSp,
			ID:   child.Connector.NonVisualConnectorProperties.CommonNonVisualProperties.ID,
		}, true
	case child.GraphicFrame != nil:
		if child.GraphicFrame.NonVisualGraphicFrameProperties == nil ||
			child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties == nil {
			return ShapeOrder{}, false
		}

		return ShapeOrder{
			Kind: ShapeOrderGraphicFrame,
			ID:   child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties.ID,
		}, true
	case child.GroupShape != nil:
		if child.GroupShape.NonVisualGroupShapeProperties == nil ||
			child.GroupShape.NonVisualGroupShapeProperties.CommonNonVisualProperties == nil {
			return ShapeOrder{}, false
		}

		return ShapeOrder{
			Kind: ShapeOrderGrpSp,
			ID:   child.GroupShape.NonVisualGroupShapeProperties.CommonNonVisualProperties.ID,
		}, true
	}

	return ShapeOrder{}, false
}

// GetGroups provides a function to get the group shapes (p:grpSp) by given
// slide id, in the document order of the shape tree of the slide. The groups
// (including the nested groups) are returned by value: edits of the returned
// slice do not affect the slide.
func (f *File) GetGroups(slideID int) ([]GroupShape, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	var groups []GroupShape
	for i := range slide.CommonSlideData.ShapeTree.Children {
		if child := slide.CommonSlideData.ShapeTree.Children[i].GroupShape; child != nil {
			group := newGroupShape(child)
			groups = append(groups, *group)
		}
	}

	return groups, nil
}

// CreateShape provides the function to create  a new shape by given slide id and
// returns the id of the shape in the slide after it appended.
func (f *File) CreateShape(slideID int, shapeProperties DecodeShapeProperties, textBody DecodeTextBody) (int, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return -1, err
	}

	// the shape id must be unique in the whole shape tree (sp + pic +
	// cxnSp), the same way AddImage and CreateConnector allocate shape ids
	shapeID := f.nextShapeID(slide)

	newShape := newDecodeShape(shapeID, shapeProperties, textBody)

	// the new shape is appended to the end of the shape tree: it is drawn
	// above the existing shapes of the slide
	slide.CommonSlideData.ShapeTree.Children = append(slide.CommonSlideData.ShapeTree.Children, decodeShapeTreeChild{Shape: &newShape})

	return shapeID, nil
}

// newDecodeShape provides a function to create the shape of the shape tree
// (p:sp) with the given id, the shape properties and the text body. The body
// properties element is required in the text body by the schema, the shape
// non-visual properties and the non-visual properties elements are expected
// by the consumers (PowerPoint writes them for every shape, python-pptx
// requires the former).
func newDecodeShape(shapeID int, shapeProperties DecodeShapeProperties, textBody DecodeTextBody) decodeShape {
	if textBody.BodyProperties == nil {
		textBody.BodyProperties = &DecodeBodyProperties{}
	}

	return decodeShape{
		NonVisualShapeProperties: &decodeNonVisualShapeProperties{
			CommonNonVisualProperties: &decodeCommonNonVisualProperties{
				ID: shapeID,
			},
			CommonNonVisualShapeProperties: &decodeCommonNonVisualShapeProperties{},
			NonVisualProperties:            &decodeNonVisualProperties{},
		},
		ShapeProperties: &shapeProperties,
		TextBody:        &textBody,
	}
}

// CreateTextbox provides a function to create a new text box on the slide by
// the given slide id: the text box is the shape with the preset geometry
// "rect" and the text box marker (the txBox attribute of the cNvSpPr
// element), at the given position (the x and the y coordinates of the top
// left corner, in EMU) and with the given size (the cx and the cy extents,
// in EMU), with the given text (the same text the method SetShapeText sets:
// one run per line, a line break between the lines). It returns the id of
// the text box in the slide after it appended.
//
//	f.CreateTextbox(256, 914400, 914400, 5486400, 1828800, "Hello")
func (f *File) CreateTextbox(slideID int, x, y, cx, cy int, text string) (int, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return -1, err
	}

	shapeProperties := DecodeShapeProperties{
		Xfrm: &DecodeXfrm{
			Offset:  &Offset{X: x, Y: y},
			Extents: &Extents{CX: cx, CY: cy},
		},
		PresetGeometry: &DecodePresetGeometry{Preset: "rect"},
	}
	textBody := DecodeTextBody{
		BodyProperties: &DecodeBodyProperties{},
		Paragraph:      []DecodeParagraph{newSetShapeTextParagraph(text)},
	}

	// the shape id must be unique in the whole shape tree (sp + pic +
	// cxnSp), the same way CreateShape allocates shape ids
	shapeID := f.nextShapeID(slide)

	shape := newDecodeShape(shapeID, shapeProperties, textBody)
	textBox := true
	shape.NonVisualShapeProperties.CommonNonVisualShapeProperties.TxBox = &textBox

	// the new text box is appended to the end of the shape tree: it is
	// drawn above the existing shapes of the slide
	slide.CommonSlideData.ShapeTree.Children = append(slide.CommonSlideData.ShapeTree.Children, decodeShapeTreeChild{Shape: &shape})

	return shapeID, nil
}

// DeleteShape provides a function to delete shape on slide by given shape id.
func (f *File) DeleteShape(slideID int, shapeID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	children := slide.CommonSlideData.ShapeTree.Children

	deleteSlideIndex := -1
	for i := range children {
		if s := children[i].Shape; s != nil &&
			s.NonVisualShapeProperties != nil &&
			s.NonVisualShapeProperties.CommonNonVisualProperties != nil &&
			s.NonVisualShapeProperties.CommonNonVisualProperties.ID == shapeID {

			deleteSlideIndex = i

			break
		}
	}

	if deleteSlideIndex == -1 {
		return ErrShapeNotExist{shapeID}
	}

	slide.CommonSlideData.ShapeTree.Children = append(children[:deleteSlideIndex], children[deleteSlideIndex+1:]...)

	return nil
}

// GetGroupShapeProperties provides a function to get group shape properties by given slide id.
func (f *File) GetGroupShapeProperties(slideID int) (*decodeGroupShapeProperties, error) {
	s, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	return s.getGroupShapeProperties(), err
}

// getGroupShapeProperties returns group shape properties of the slide.
func (ds *decodeSlide) getGroupShapeProperties() *decodeGroupShapeProperties {
	return ds.CommonSlideData.ShapeTree.GroupShapeProperties
}

// GetNonVisualGroupShapeProperties provides a function to get non visual group shape properties by given slide id.
func (f *File) GetNonVisualGroupShapeProperties(slideID int) (*decodeNonVisualGroupShapeProperties, error) {
	s, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	return s.getNonVisualGroupShapeProperties(), err
}

// NonVisualGroupShapeProperties returns non visual group shape properties of the slide.
func (ds *decodeSlide) getNonVisualGroupShapeProperties() *decodeNonVisualGroupShapeProperties {
	return ds.CommonSlideData.ShapeTree.NonVisualGroupShapeProperties
}

// DeleteSlide provides a function to delete slide in a presentation by given slide id.
func (f *File) DeleteSlide(slideID int) error {
	if idx, _ := f.GetSlideIndex(slideID); f.SlideCount == 1 || idx == -1 {
		return nil
	}

	presentation, _ := f.presentationReader()
	presentationRels, _ := f.relsReader(f.getPresentationRelsPath())

	for idx, v := range presentation.Slides.Slide {
		if v.SlideID != slideID {
			continue
		}

		presentation.Slides.Slide = append(presentation.Slides.Slide[:idx], presentation.Slides.Slide[idx+1:]...)
		var slideXML, rels string
		if presentationRels != nil {
			for _, rel := range presentationRels.Relationships {
				if rel.ID == v.RelationshipID {
					slideXML = f.getSlidePath(rel.Target)
					rels = "ppt/slides/_rels/" + strings.TrimPrefix(slideXML, "ppt/slides/") + ".rels"
				}
			}
		}

		target := f.deleteSlideFromPresentationRels(v.RelationshipID)
		dir := filepath.ToSlash(filepath.Dir(target))
		base := filepath.Base(target)

		// Update [Content_Types].xml (the part name always uses forward
		// slashes, on all platforms)
		_ = f.removeContentTypesPart(ContentTypeSlideML, target)
		_ = f.removeContentTypesPart(ContentTypeRelationships,
			filepath.ToSlash(filepath.Join(dir, "_rels", base+".rels")))

		// delete the notes slide of the slide (the part, the rels part and
		// the content types; the notesSlide relationship of the slide is
		// removed together with the slide rels part)
		if notesPath, ok := f.getNotesSlidePath(v.SlideID); ok {
			notesBase := filepath.Base(notesPath)
			notesRelsPath := "ppt/notesSlides/_rels/" + notesBase + ".rels"
			_ = f.removeContentTypesPart(ContentTypeNotesSlideML, notesPath)
			_ = f.removeContentTypesPart(ContentTypeRelationships, "ppt/notesSlides/_rels/"+notesBase+".rels")
			f.Pkg.Delete(notesPath)
			f.Pkg.Delete(notesRelsPath)
			f.Relationships.Delete(notesRelsPath)
			f.NotesSlides.Delete(notesPath)
			f.xmlAttr.Delete(notesPath)
		}

		delete(f.slideMap, v.SlideID)
		f.Pkg.Delete(slideXML)
		f.Pkg.Delete(rels)
		f.Relationships.Delete(rels)
		f.Slide.Delete(slideXML)
		f.xmlAttr.Delete(slideXML)
		f.SlideCount--
	}

	// TODO: setActiveSlide
	//index, err := f.GetSlideIndex(f.getActiveSlideID())
	//f.SetActiveSlide(index)
	return nil
}

// deleteSlideFromPresentationRels provides a function to remove slide
// relationships by given relationships ID in the file presentation.xml.rels.
func (f *File) deleteSlideFromPresentationRels(rID string) string {
	rels, _ := f.relsReader(f.getPresentationRelsPath())
	rels.mu.Lock()
	defer rels.mu.Unlock()
	for k, v := range rels.Relationships {
		if v.ID == rID {
			rels.Relationships = append(rels.Relationships[:k], rels.Relationships[k+1:]...)
			return v.Target
		}
	}
	return ""
}

// GetSlideIndex provides a function to get a slide index of the presentation by
// the given slide id. If slide doesn't exist, it will return an integer type value -1.
func (f *File) GetSlideIndex(slideID int) (int, error) {
	for index, id := range f.GetSlideList() {
		if id == slideID {
			return index, nil
		}
	}
	return -1, nil
}

// GetSlideList provides a function to get slides of the presentation.
func (f *File) GetSlideList() (list []int) {
	presentation, _ := f.presentationReader()
	if presentation != nil {
		for _, slide := range presentation.Slides.Slide {
			list = append(list, slide.SlideID)
		}
	}
	return
}

// GetActiveSlideIndex provides a function to get active slide index of the
// presentation. If not found the active slide will be return integer 0.
func (f *File) GetActiveSlideIndex() (index int) {
	slideID := f.getActiveSlideID()
	presentation, _ := f.presentationReader()
	if presentation != nil {
		for idx, slide := range presentation.Slides.Slide {
			if slide.SlideID == slideID {
				index = idx
				return
			}
		}
	}
	return
}

// getActiveSlideID provides a function to get active slide ID of the
// presentation. If not found the active slide will be return integer 0.
func (f *File) getActiveSlideID() int {
	presentation, _ := f.presentationReader()
	if presentation != nil {
		// TODO: get active slide
		if len(presentation.Slides.Slide) >= 1 {
			return presentation.Slides.Slide[0].SlideID
		}
	}
	return 0
}
