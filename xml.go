// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import "encoding/xml"

var (
	// NameSpaceDocumentPropertiesVariantTypes is the xmlns:vt attribute of
	// the document properties variant types namespace.
	NameSpaceDocumentPropertiesVariantTypes = xml.Attr{Name: xml.Name{Local: "vt", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"}
	// NameSpaceDrawing2016SVG is the xmlns:asvg attribute of the
	// DrawingML 2016 SVG namespace.
	NameSpaceDrawing2016SVG = xml.Attr{Name: xml.Name{Local: "asvg", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/drawing/2016/SVG/main"}
	// NameSpaceDrawingML is the xmlns:a attribute of the DrawingML main
	// namespace.
	NameSpaceDrawingML = xml.Attr{Name: xml.Name{Local: "a", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/drawingml/2006/main"}
	// NameSpaceDrawingMLA14 is the xmlns:a14 attribute of the DrawingML
	// 2010 namespace.
	NameSpaceDrawingMLA14 = xml.Attr{Name: xml.Name{Local: "a14", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/drawing/2010/main"}
	// NameSpaceDrawingMLChart is the xmlns:c attribute of the DrawingML
	// chart namespace.
	NameSpaceDrawingMLChart = xml.Attr{Name: xml.Name{Local: "c", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/drawingml/2006/chart"}
	// NameSpaceDrawingMLSlicer is the xmlns:sle attribute of the DrawingML
	// slicer 2010 namespace.
	NameSpaceDrawingMLSlicer = xml.Attr{Name: xml.Name{Local: "sle", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/drawing/2010/slicer"}
	// NameSpaceDrawingMLSlicerX15 is the xmlns:sle15 attribute of the
	// DrawingML slicer 2012 namespace.
	NameSpaceDrawingMLSlicerX15 = xml.Attr{Name: xml.Name{Local: "sle15", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/drawing/2012/slicer"}
	// SourceRelationship is the xmlns:r attribute of the office document
	// relationships namespace.
	SourceRelationship = xml.Attr{Name: xml.Name{Local: "r", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
	// SourceRelationshipCompatibility is the xmlns:mc attribute of the
	// markup compatibility namespace.
	SourceRelationshipCompatibility = xml.Attr{Name: xml.Name{Local: "mc", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/markup-compatibility/2006"}
	// NameSpacePresentationML is the xmlns:p attribute of the
	// PresentationML main namespace.
	NameSpacePresentationML = xml.Attr{Name: xml.Name{Local: "p", Space: "xmlns"}, Value: "http://schemas.openxmlformats.org/presentationml/2006/main"}
	// NameSpacePowerPointR14 is the xmlns:p14 attribute of the PowerPoint
	// 2010 namespace.
	NameSpacePowerPointR14 = xml.Attr{Name: xml.Name{Local: "p14", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/powerpoint/2010/main"}
	// NameSpacePowerPointR15 is the xmlns:p15 attribute of the PowerPoint
	// 2012 namespace.
	NameSpacePowerPointR15 = xml.Attr{Name: xml.Name{Local: "p15", Space: "xmlns"}, Value: "http://schemas.microsoft.com/office/powerpoint/2012/main"}
)

const (
	// MaxFilePathLength is the max length of a file path in the zip archive.
	MaxFilePathLength = 207
	// StreamChunkSize is the size of the chunk of the streamed data.
	StreamChunkSize = 1 << 24
	// UnzipSizeLimit is the default max total size of the content of the
	// zip archive of the presentation (1000 MB) that is protected from the
	// zip bomb.
	UnzipSizeLimit = 1000 << 24
)

const (
	// ContentTypePresentationML is the content type of the presentation
	// part (ppt/presentation.xml).
	ContentTypePresentationML = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
	// ContentTypeSlideML is the content type of the slide part.
	ContentTypeSlideML = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
	// ContentTypeSlideLayoutML is the content type of the slide layout
	// part.
	ContentTypeSlideLayoutML = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
	// ContentTypeSlideMasterML is the content type of the slide master
	// part.
	ContentTypeSlideMasterML = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
	// ContentTypeNotesMasterML is the content type of the notes master
	// part.
	ContentTypeNotesMasterML = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
	// ContentTypeNotesSlideML is the content type of the notes slide part.
	ContentTypeNotesSlideML = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
	// ContentTypeThemeML is the content type of the theme part.
	ContentTypeThemeML = "application/vnd.openxmlformats-officedocument.theme+xml"
	// ContentTypeChartML is the content type of the chart part.
	ContentTypeChartML = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
	// ContentTypeRelationships is the content type of the relationships
	// part (the .rels files of the package).
	ContentTypeRelationships = "application/vnd.openxmlformats-package.relationships+xml"
	// ContentTypeVBA is the content type of the VBA project part.
	ContentTypeVBA = "application/vnd.ms-office.vbaProject"
	// NameSpaceDrawingMLMain is the uri of the DrawingML main namespace
	// (the transitional namespace).
	NameSpaceDrawingMLMain = "http://schemas.openxmlformats.org/drawingml/2006/main"
	// NameSpaceExtendedProperties is the uri of the extended properties
	// namespace.
	NameSpaceExtendedProperties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
	// NameSpaceXML is the uri of the XML namespace.
	NameSpaceXML = "http://www.w3.org/XML/1998/namespace"
	// SourceRelationshipCustomProperties is the type of the relationship
	// to the custom properties part.
	SourceRelationshipCustomProperties = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
	// SourceRelationshipChart is the type of the relationship to the chart part.
	SourceRelationshipChart = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
	// SourceRelationshipHyperlink is the type of the external hyperlink relationship.
	SourceRelationshipHyperlink = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
	// SourceRelationshipImage is the type of the relationship to the image (media) part.
	SourceRelationshipImage = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
	// SourceRelationshipNotesMaster is the type of the relationship to the notes master part.
	SourceRelationshipNotesMaster = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
	// SourceRelationshipNotesSlide is the type of the relationship to the notes slide part.
	SourceRelationshipNotesSlide = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
	// SourceRelationshipOfficeDocument is the type of the relationship to the presentation part of the office document.
	SourceRelationshipOfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
	// SourceRelationshipSlide is the type of the relationship to the slide part.
	SourceRelationshipSlide = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
	// SourceRelationshipSlideLayout is the type of the relationship to the slide layout part.
	SourceRelationshipSlideLayout = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
	// SourceRelationshipSlideMaster is the type of the relationship to the slide master part.
	SourceRelationshipSlideMaster = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
	// SourceRelationshipTheme is the type of the relationship to the theme part.
	SourceRelationshipTheme = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
	// StrictNameSpaceDocumentPropertiesVariantTypes is the uri of the
	// document properties variant types namespace (the strict namespace).
	StrictNameSpaceDocumentPropertiesVariantTypes = "http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes"
	// StrictNameSpaceDrawingMLMain is the uri of the DrawingML main namespace (the strict namespace).
	StrictNameSpaceDrawingMLMain = "http://purl.oclc.org/ooxml/drawingml/main"
	// StrictNameSpaceExtendedProperties is the uri of the extended properties namespace (the strict namespace).
	StrictNameSpaceExtendedProperties = "http://purl.oclc.org/ooxml/officeDocument/extendedProperties"

	// NameSpacePresentationMLMain is the uri of the PresentationML main namespace (the transitional namespace).
	NameSpacePresentationMLMain = "http://schemas.openxmlformats.org/presentationml/2006/main"
	// StrictNameSpacePresentationMLMain is the uri of the PresentationML main namespace (the strict namespace).
	StrictNameSpacePresentationMLMain = "http://purl.oclc.org/ooxml/presentationml/main"
)

const (
	defaultXMLPathSlide           = "ppt/slides/slide1.xml"
	defaultXMLPathSlideRels       = "ppt/slides/_rels/slide1.xml.rels"
	defaultXMLPathSlideLayout     = "ppt/slideLayouts/slideLayout1.xml"
	defaultXMLPathSlideLayoutRels = "ppt/slideLayouts/_rels/slideLayout1.xml.rels"
	defaultXMLPathSlideMaster     = "ppt/slideMasters/slideMaster1.xml"
	defaultXMLPathSlideMasterRels = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
	defaultXMLPathNotesMaster     = "ppt/notesMasters/notesMaster1.xml"
	defaultXMLPathNotesMasterRels = "ppt/notesMasters/_rels/notesMaster1.xml.rels"
	defaultXMLPathTheme           = "ppt/theme/theme1.xml"
)

const (
	defaultXMLPathContentTypes     = "[Content_Types].xml"
	defaultXMLPathDocPropsApp      = "docProps/app.xml"
	defaultXMLPathDocPropsCore     = "docProps/core.xml"
	defaultXMLPathPresentation     = "ppt/presentation.xml"
	defaultXMLPathPresProps        = "ppt/presProps.xml"
	defaultXMLPathPresentationRels = "ppt/_rels/presentation.xml.rels"
	defaultXMLPathRels             = "_rels/.rels"
)

const (
	defaultXMLThemeID       = "rId1"
	defaultXMLMasterSlideID = "rId2"
	defaultXMLSlideRID      = "rId3"
	defaultXMLSlideID       = 256
	defaultXMLShapeID       = 7
)

const (
	// MaxFieldLength is the max length of the text of the field (the a:fld
	// element) of the paragraph.
	MaxFieldLength = 255
)

// supportedContentTypes defined supported file format types.
var supportedContentTypes = map[string]string{
	".pptx": ContentTypePresentationML,
}

// innerXML holds parts of XML content currently not unmarshal.
type innerXML struct {
	Content string `xml:",innerxml"`
}

// XMLBool is a boolean type that is marshaled to and unmarshaled from XML
// using the values "1" and "0", as required by the Office Open XML format.
type XMLBool bool

// MarshalXMLAttr provides a function to marshal the attribute with the given
// name.
func (b XMLBool) MarshalXMLAttr(name xml.Name) (xml.Attr, error) {
	val := "0"
	if b {
		val = "1"
	}
	return xml.Attr{Name: name, Value: val}, nil
}

// boolToXMLBool provides a function to convert a pointer to bool to a
// pointer to XMLBool.
func boolToXMLBool(b *bool) *XMLBool {
	if b == nil {
		return nil
	}
	v := XMLBool(*b)
	return &v
}

// alternateContent directly maps the mc:AlternateContent element (the
// markup compatibility container, the content is preserved as-is).
type alternateContent struct {
	XMLNSMC string `xml:"xmlns:mc,attr,omitempty"`
	Content string `xml:",innerxml"`
}
