// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	crand "crypto/rand"
	"encoding/xml"
	"fmt"
	"sync"
)

type encodeSlide struct {
	mu                     sync.Mutex
	XMLName                xml.Name                `xml:"p:sld"`
	XMLNSA                 string                  `xml:"xmlns:a,attr"`
	XMLNSP                 string                  `xml:"xmlns:p,attr"`
	XMLNSR                 string                  `xml:"xmlns:r,attr"`
	XMLNSP14               string                  `xml:"xmlns:p14,attr"`
	XMLNSP15               string                  `xml:"xmlns:p15,attr"`
	XMLNSMC                string                  `xml:"xmlns:mc,attr"`
	CommonSlideData        encodeSlideData         `xml:"p:cSld"`
	ColorMapOverride       *encodeColorMapOverride `xml:"p:clrMapOvr,omitempty"`
	Transition             *SlideTransition        `xml:"p:transition,omitempty"`
	Timing                 *innerXML               `xml:"p:timing,omitempty"`
	AlternateContent       *alternateContent       `xml:"mc:AlternateContent"`
	DecodeAlternateContent *innerXML               `xml:"http://schemas.openxmlformats.org/markup-compatibility/2006 AlternateContent"`
	ExtLst                 *ExtLst                 `xml:"p:extLst,omitempty"`
}

// slideLayoutPart mirrors the Slide struct for the serialize of the slide
// layout part (the p:sldLayout root element).
type slideLayoutPart struct {
	XMLName          xml.Name                `xml:"p:sldLayout"`
	XMLNSA           string                  `xml:"xmlns:a,attr"`
	XMLNSP           string                  `xml:"xmlns:p,attr"`
	XMLNSR           string                  `xml:"xmlns:r,attr"`
	XMLNSP14         string                  `xml:"xmlns:p14,attr"`
	XMLNSP15         string                  `xml:"xmlns:p15,attr"`
	XMLNSMC          string                  `xml:"xmlns:mc,attr"`
	CommonSlideData  encodeSlideData         `xml:"p:cSld"`
	ColorMapOverride *encodeColorMapOverride `xml:"p:clrMapOvr,omitempty"`
	Transition       *SlideTransition        `xml:"p:transition,omitempty"`
	Timing           *innerXML               `xml:"p:timing,omitempty"`
	AlternateContent *alternateContent       `xml:"mc:AlternateContent"`
	ExtLst           *innerXML               `xml:"p:extLst,omitempty"`
}

// slideMasterPart mirrors the Slide struct for the serialize of the slide
// master part (the p:sldMaster root element).
type slideMasterPart struct {
	XMLName           xml.Name            `xml:"p:sldMaster"`
	XMLNSA            string              `xml:"xmlns:a,attr"`
	XMLNSP            string              `xml:"xmlns:p,attr"`
	XMLNSR            string              `xml:"xmlns:r,attr"`
	XMLNSP14          string              `xml:"xmlns:p14,attr"`
	XMLNSP15          string              `xml:"xmlns:p15,attr"`
	XMLNSMC           string              `xml:"xmlns:mc,attr"`
	CommonSlideData   encodeSlideData     `xml:"p:cSld"`
	ColorMap          *ColorMap           `xml:"p:clrMap"`
	SlideLayoutIDList *innerXML           `xml:"p:sldLayoutIdLst"`
	Transition        *SlideTransition    `xml:"p:transition"`
	Timing            *innerXML           `xml:"p:timing"`
	HeaderFooter      *decodeHeaderFooter `xml:"p:hf"`
	TextStyles        *textStylesPart     `xml:"p:txStyles"`
	ExtLst            *innerXML           `xml:"p:extLst"`
}

type encodeSlideData struct {
	// Name is the name attribute of the common slide data (p:cSld) element
	// (the name of the layout for the slide layout parts).
	Name        string            `xml:"name,attr,omitempty"`
	Background  *encodeBackground `xml:"p:bg,omitempty"`
	ShapeTree   encodeShapeTree   `xml:"p:spTree"`
	CustDataLst *innerXML         `xml:"p:custDataLst,omitempty"`
	Controls    *innerXML         `xml:"p:controls,omitempty"`
	ExtLst      *ExtLst           `xml:"p:extLst,omitempty"`
}

// bg defines the slide background (p:bg) element of the common slide data.
type encodeBackground struct {
	BGProperties *encodeBGProperties `xml:"p:bgPr,omitempty"`
	BGRef        *BGRef              `xml:"p:bgRef,omitempty"`
}

// bgProperties defines the background properties (p:bgPr) element.
type encodeBGProperties struct {
	NoFill        *NoFill          `xml:"a:noFill,omitempty"`
	SolidFill     *encodeSolidFill `xml:"a:solidFill,omitempty"`
	GradientFill  *GradientFill    `xml:"a:gradFill,omitempty"`
	BlipFill      *innerXML        `xml:"a:blipFill,omitempty"`
	PatternedFill *PatternedFill   `xml:"a:pattFill,omitempty"`
	GroupFill     *innerXML        `xml:"a:grpFill,omitempty"`
	EffectList    *innerXML        `xml:"a:effectLst,omitempty"`
	EffectDag     *innerXML        `xml:"a:effectDag,omitempty"`
	ExtLst        *innerXML        `xml:"a:extLst,omitempty"`
}

// shapeTreeChildKind is the kind of a child of the slide shape tree.
type shapeTreeChildKind int

const (
	shapeTreeChildSp shapeTreeChildKind = iota
	shapeTreeChildPic
	shapeTreeChildCxnSp
	shapeTreeChildGraphicFrame
	shapeTreeChildGroupShape
)

// shapeTreeOrderEntry is one entry of the document order of the shape tree
// children: the kind of the child and the index of the element.
type shapeTreeOrderEntry struct {
	kind  shapeTreeChildKind
	index int
}

type encodeShapeTree struct {
	NonVisualGroupShapeProperties *encodeNonVisualGroupShapeProperties `xml:"p:nvGrpSpPr,omitempty"`
	GroupShapeProperties          *encodeGroupShapeProperties          `xml:"p:grpSpPr,omitempty"`
	Shape                         []encodeShape                        `xml:"p:sp"`
	Picture                       []encodePicture                      `xml:"p:pic"`
	Connector                     []encodeConnector                    `xml:"p:cxnSp"`
	GraphicFrame                  []encodeGraphicFrame                 `xml:"p:graphicFrame"`
	GroupShape                    []encodeGroupShape                   `xml:"p:grpSp"`
	// shapeOrder is the document order of the children (sp/pic/cxnSp/
	// graphicFrame/grpSp) of the shape tree, the z-order of the shapes; when
	// it is empty (the shape tree is built without the document order) the
	// children are emitted as blocks in the struct field order
	shapeOrder []shapeTreeOrderEntry
}

// MarshalXML writes the shape tree, keeping the document order of the
// shapes, so the z-order of a modified slide is preserved on save. The
// element names are written with the literal prefixes, the same way the
// struct tags of the slide do it.
func (st encodeShapeTree) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	return st.marshalShapeTree(e, "p:spTree")
}

// encodeGroupShape directly maps the grpSp element (the group shape) of the
// shape tree.
type encodeGroupShape struct {
	encodeShapeTree
}

// MarshalXML writes the group shape with the p:grpSp element name (the
// content is the same as the shape tree).
func (g encodeGroupShape) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	return g.encodeShapeTree.marshalShapeTree(e, "p:grpSp")
}

// marshalShapeTree writes the shape tree (or the group shape, with the
// p:grpSp element name), keeping the document order of the children, so the
// z-order of the shapes is preserved on save. The element names are written
// with the literal prefixes, the same way the struct tags of the slide do
// it.
func (st encodeShapeTree) marshalShapeTree(e *xml.Encoder, name string) error {
	start := xml.StartElement{Name: xml.Name{Local: name}}
	if err := e.EncodeToken(start); err != nil {
		return err
	}

	if st.NonVisualGroupShapeProperties != nil {
		if err := e.EncodeElement(st.NonVisualGroupShapeProperties, xml.StartElement{
			Name: xml.Name{Local: "p:nvGrpSpPr"},
		}); err != nil {
			return err
		}
	}
	if st.GroupShapeProperties != nil {
		if err := e.EncodeElement(st.GroupShapeProperties, xml.StartElement{
			Name: xml.Name{Local: "p:grpSpPr"},
		}); err != nil {
			return err
		}
	}

	emit := func(name string, v interface{}) error {
		return e.EncodeElement(v, xml.StartElement{Name: xml.Name{Local: name}})
	}

	if len(st.shapeOrder) == 0 {
		// the document order is not recorded: the children are emitted as
		// blocks in the struct field order, the same as before the order
		// was introduced
		for i := range st.Shape {
			if err := emit("p:sp", &st.Shape[i]); err != nil {
				return err
			}
		}
		for i := range st.Picture {
			if err := emit("p:pic", &st.Picture[i]); err != nil {
				return err
			}
		}
		for i := range st.Connector {
			if err := emit("p:cxnSp", &st.Connector[i]); err != nil {
				return err
			}
		}
		for i := range st.GraphicFrame {
			if err := emit("p:graphicFrame", &st.GraphicFrame[i]); err != nil {
				return err
			}
		}
		for i := range st.GroupShape {
			if err := emit("p:grpSp", &st.GroupShape[i]); err != nil {
				return err
			}
		}
	} else {
		for i := range st.shapeOrder {
			entry := &st.shapeOrder[i]
			switch entry.kind {
			case shapeTreeChildSp:
				if err := emit("p:sp", &st.Shape[entry.index]); err != nil {
					return err
				}
			case shapeTreeChildPic:
				if err := emit("p:pic", &st.Picture[entry.index]); err != nil {
					return err
				}
			case shapeTreeChildCxnSp:
				if err := emit("p:cxnSp", &st.Connector[entry.index]); err != nil {
					return err
				}
			case shapeTreeChildGraphicFrame:
				if err := emit("p:graphicFrame", &st.GraphicFrame[entry.index]); err != nil {
					return err
				}
			case shapeTreeChildGroupShape:
				if err := emit("p:grpSp", &st.GroupShape[entry.index]); err != nil {
					return err
				}
			}
		}
	}

	return e.EncodeToken(xml.EndElement{Name: start.Name})
}

type encodeNonVisualGroupShapeProperties struct {
	CommonNonVisualProperties           *encodeCommonNonVisualProperties     `xml:"p:cNvPr"`
	CommonNonVisualGroupShapeProperties *CommonNonVisualGroupShapeProperties `xml:"p:cNvGrpSpPr"`
	NonVisualProperties                 *encodeNonVisualProperties           `xml:"p:nvPr"`
}

type encodeGroupShapeProperties struct {
	Xfrm *encodeXfrm `xml:"a:xfrm"`
}

type encodeXfrm struct {
	Offset       *Offset  `xml:"a:off"`
	Extents      *Extents `xml:"a:ext"`
	ChildOffset  *Offset  `xml:"a:chOff"`
	ChildExtents *Extents `xml:"a:chExt"`
	Rot          *int     `xml:"rot,attr,omitempty"`
	FlipH        *int     `xml:"flipH,attr,omitempty"`
	FlipV        *int     `xml:"flipV,attr,omitempty"`
}

type encodeShape struct {
	NonVisualShapeProperties *encodeNonVisualShapeProperties `xml:"p:nvSpPr"`
	ShapeProperties          *encodeShapeProperties          `xml:"p:spPr"`
	Style                    *innerXML                       `xml:"p:style,omitempty"`
	TextBody                 *encodeTextBody                 `xml:"p:txBody,omitempty"`
}

type encodeNonVisualShapeProperties struct {
	CommonNonVisualProperties      *encodeCommonNonVisualProperties      `xml:"p:cNvPr"`
	CommonNonVisualShapeProperties *encodeCommonNonVisualShapeProperties `xml:"p:cNvSpPr"`
	NonVisualProperties            *encodeNonVisualProperties            `xml:"p:nvPr"`
}

type encodeNonVisualProperties struct {
	Ph          *Ph       `xml:"p:ph,omitempty"`
	CustDataLst *innerXML `xml:"p:custDataLst,omitempty"`
	ExtLst      *innerXML `xml:"p:extLst,omitempty"`
}

// Picture defines a picture shape (p:pic) in the slide shape tree.
type encodePicture struct {
	NonVisualPictureProperties *encodeNonVisualPictureProperties `xml:"p:nvPicPr"`
	BlipFill                   *BlipFill                         `xml:"p:blipFill"`
	ShapeProperties            *encodeShapeProperties            `xml:"p:spPr"`
}

// NonVisualPictureProperties defines the non-visual properties of a picture
// (p:nvPicPr).
type encodeNonVisualPictureProperties struct {
	CommonNonVisualProperties        *encodeCommonNonVisualProperties        `xml:"p:cNvPr"`
	CommonNonVisualPictureProperties *encodeCommonNonVisualPictureProperties `xml:"p:cNvPicPr"`
	NonVisualProperties              *encodeNonVisualProperties              `xml:"p:nvPr"`
}

// CommonNonVisualPictureProperties defines the common non-visual properties
// of a picture (p:cNvPicPr).
type encodeCommonNonVisualPictureProperties struct {
	PreferRelativeResize *int      `xml:"preferRelativeResize,attr,omitempty"`
	PicLocks             *PicLocks `xml:"a:picLocks,omitempty"`
}

// PicLocks defines the picture locks (a:picLocks) element of the common
// non-visual properties of the picture.
type PicLocks struct {
	NoChangeAspect *XMLBool `xml:"noChangeAspect,attr,omitempty"`
}

// Connector defines a connector shape (p:cxnSp) in the slide shape tree.
type encodeConnector struct {
	NonVisualConnectorProperties *encodeNonVisualConnectorProperties `xml:"p:nvCxnSpPr"`
	ShapeProperties              *encodeShapeProperties              `xml:"p:spPr"`
}

// NonVisualConnectorProperties defines the non-visual properties of a
// connector (p:nvCxnSpPr).
type encodeNonVisualConnectorProperties struct {
	CommonNonVisualProperties          *encodeCommonNonVisualProperties    `xml:"p:cNvPr"`
	CommonNonVisualConnectorProperties *CommonNonVisualConnectorProperties `xml:"p:cNvCxnSpPr"`
	NonVisualProperties                *encodeNonVisualProperties          `xml:"p:nvPr"`
}

// CommonNonVisualConnectorProperties defines the common non-visual properties
// of a connector (p:cNvCxnSpPr): the shapes the ends of the connector are
// attached to (the a:stCxn and the a:endCxn elements). The connector that
// follows the attached shapes in the editor needs both elements: without
// them the connector is a static line.
type CommonNonVisualConnectorProperties struct {
	StCxn  *Connection `xml:"stCxn,omitempty"`
	EndCxn *Connection `xml:"endCxn,omitempty"`
}

// MarshalXML writes the cNvCxnSpPr element: the connection elements are
// written with the "a:" prefix (the field tags match the local names of the
// elements only, so the same type serves the decode and the encode).
func (p CommonNonVisualConnectorProperties) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	if err := e.EncodeToken(start); err != nil {
		return err
	}
	if p.StCxn != nil {
		if err := e.EncodeElement(p.StCxn, xml.StartElement{Name: xml.Name{Local: "a:stCxn"}}); err != nil {
			return err
		}
	}
	if p.EndCxn != nil {
		if err := e.EncodeElement(p.EndCxn, xml.StartElement{Name: xml.Name{Local: "a:endCxn"}}); err != nil {
			return err
		}
	}
	return e.EncodeToken(xml.EndElement{Name: start.Name})
}

// Connection defines the shape connection (the a:stCxn or the a:endCxn
// element) of the connector: the id of the connected shape (the id attribute
// of the p:cNvPr element) and the index of its connection site (the idx
// attribute). The connection site indices of the common shapes (the rect,
// the roundRect): 0 is the top, 1 is the left, 2 is the bottom, 3 is the
// right side of the shape.
type Connection struct {
	ID  int `xml:"id,attr"`
	Idx int `xml:"idx,attr"`
}

// BlipFill defines the blip fill (p:blipFill) element of a picture.
type BlipFill struct {
	Blip    *Blip    `xml:"a:blip"`
	SrcRect *SrcRect `xml:"a:srcRect,omitempty"`
	Stretch *Stretch `xml:"a:stretch"`
}

// SrcRect defines the source rectangle (a:srcRect) element of the blip fill:
// the crop of the source image, in thousandths of a percent (ST_Percentage).
type SrcRect struct {
	Left   *int `xml:"l,attr,omitempty"`
	Top    *int `xml:"t,attr,omitempty"`
	Right  *int `xml:"r,attr,omitempty"`
	Bottom *int `xml:"b,attr,omitempty"`
}

// Blip defines the blip (a:blip) element of the blip fill. The image part is
// referenced by the relationship id in the embed attribute.
type Blip struct {
	Embed       string       `xml:"r:embed,attr"`
	AlphaModFix *AlphaModFix `xml:"a:alphaModFix,omitempty"`
}

// AlphaModFix defines the alpha modulation fix (a:alphaModFix) element of
// the blip.
type AlphaModFix struct {
	Amount *int `xml:"amt,attr,omitempty"`
}

// Stretch defines the stretch (a:stretch) element of the blip fill.
type Stretch struct {
	FillRect *FillRect `xml:"a:fillRect"`
}

// FillRect defines the fill rectangle (a:fillRect) element of the stretch.
type FillRect struct {
	Left  *int `xml:"l,attr,omitempty"`
	Top   *int `xml:"t,attr,omitempty"`
	Right *int `xml:"r,attr,omitempty"`
	Bot   *int `xml:"b,attr,omitempty"`
}

// ColorMapOverride defines the color map override (p:clrMapOvr) element of
// the slide.
type encodeColorMapOverride struct {
	MasterColorMapping *MasterColorMapping `xml:"a:masterClrMapping"`
}

// MasterColorMapping defines the master color mapping (a:masterClrMapping)
// element.
type MasterColorMapping struct{}

type encodeCommonNonVisualShapeProperties struct {
	TxBox      *XMLBool    `xml:"txBox,attr,omitempty"`
	ShapeLocks *ShapeLocks `xml:"a:spLocks,omitempty"`
}

type encodeShapeProperties struct {
	Xfrm           *encodeXfrm           `xml:"a:xfrm"`
	CustomGeometry *innerXML             `xml:"a:custGeom,omitempty"`
	PresetGeometry *encodePresetGeometry `xml:"a:prstGeom,omitempty"`
	NoFill         *NoFill               `xml:"a:noFill,omitempty"`
	SolidFill      *encodeSolidFill      `xml:"a:solidFill,omitempty"`
	GradientFill   *GradientFill         `xml:"a:gradFill,omitempty"`
	BlipFill       *innerXML             `xml:"a:blipFill,omitempty"`
	PatternedFill  *PatternedFill        `xml:"a:pattFill,omitempty"`
	GroupFill      *innerXML             `xml:"a:grpFill,omitempty"`
	Ln             *encodeLine           `xml:"a:ln,omitempty"`
	EffectList     *innerXML             `xml:"a:effectLst,omitempty"`
	EffectDag      *innerXML             `xml:"a:effectDag,omitempty"`
	Scene3D        *innerXML             `xml:"a:scene3d,omitempty"`
	Shape3D        *innerXML             `xml:"a:sp3d,omitempty"`
	ExtLst         *innerXML             `xml:"a:extLst,omitempty"`
}

type encodePresetGeometry struct {
	Preset          string                 `xml:"prst,attr"`
	AdjustValueList *encodeAdjustValueList `xml:"a:avLst"`
}

// encodePresetTextWarp directly maps the prstTxWarp element of the text
// body properties.
type encodePresetTextWarp struct {
	Preset          string                 `xml:"prst,attr"`
	AdjustValueList *encodeAdjustValueList `xml:"a:avLst"`
}

// UnderlineLine defines the underline line (a:uLn) element of the run
// properties: the underline line of the text with the width (the w
// attribute, in EMU), the cap (the cap attribute: "flat", "rnd" or "sq") and
// the compound line style (the cmpd attribute: "sng", "dbl" or "thick"). The
// fill of the underline line is preserved as-is (the raw content of the
// element).
type UnderlineLine struct {
	Width    *int    `xml:"w,attr,omitempty"`
	Cap      *string `xml:"cap,attr,omitempty"`
	Compound *string `xml:"cmpd,attr,omitempty"`
	Raw      string  `xml:",innerxml"`
}

// BGRef defines the background style reference (p:bgRef) element of the
// slide background: the background of the slide is the background style of
// the theme by the index (the idx attribute), the scheme color of the style
// is preserved as-is (the raw content of the element).
type BGRef struct {
	Idx int    `xml:"idx,attr"`
	Raw string `xml:",innerxml"`
}

// GradientFill defines the gradient fill (a:gradFill) element. The
// rotWithShape, the flip and the path attributes of the element, the stops
// of the gradient and the shape of the gradient are preserved as-is (the
// raw content of the element).
type GradientFill struct {
	RotWithShape *int    `xml:"rotWithShape,attr,omitempty"`
	Flip         *string `xml:"flip,attr,omitempty"`
	Path         *string `xml:"path,attr,omitempty"`
	Raw          string  `xml:",innerxml"`
}

// PatternedFill defines the patterned fill (a:pattFill) element. The prst
// attribute is the preset of the pattern (ST_PresetPatternValue, for
// example "lt5Diag" or "darkGrid"), the foreground and the background color
// of the pattern are preserved as-is (the raw content of the element).
type PatternedFill struct {
	Prst *string `xml:"prst,attr,omitempty"`
	Raw  string  `xml:",innerxml"`
}

// SlideTransition defines the slide transition (p:transition) element. The
// spd attribute is the speed of the transition ("slow", "med" or "fast"),
// the advClick attribute is the advance of the slide on a click (0 or 1),
// the advTm attribute is the advance of the slide after a time (in
// milliseconds). The transition effect (the p:fade or the p:push element,
// the sound) is preserved as-is (the raw content of the element).
type SlideTransition struct {
	Speed          *string `xml:"spd,attr,omitempty"`
	AdvanceOnClick *int    `xml:"advClick,attr,omitempty"`
	AdvanceTimeMs  *int    `xml:"advTm,attr,omitempty"`
	Raw            string  `xml:",innerxml"`
}

// encodeLine directly maps the ln element of the shape properties, for the
// serialize on save.
type encodeLine struct {
	Width         *int             `xml:"w,attr,omitempty"`
	Cap           *string          `xml:"cap,attr,omitempty"`
	Compound      *string          `xml:"cmpd,attr,omitempty"`
	Align         *string          `xml:"algn,attr,omitempty"`
	NoFill        *NoFill          `xml:"a:noFill,omitempty"`
	SolidFill     *encodeSolidFill `xml:"a:solidFill,omitempty"`
	GradientFill  *GradientFill    `xml:"a:gradFill,omitempty"`
	PatternedFill *PatternedFill   `xml:"a:pattFill,omitempty"`
	GroupFill     *innerXML        `xml:"a:grpFill,omitempty"`
	PresetDash    *PresetDash      `xml:"a:prstDash,omitempty"`
	CustDash      *innerXML        `xml:"a:custDash,omitempty"`
	Round         *struct{}        `xml:"a:round,omitempty"`
	Bevel         *struct{}        `xml:"a:bevel,omitempty"`
	Miter         *struct{}        `xml:"a:miter,omitempty"`
	HeadEnd       *LineEnd         `xml:"a:headEnd,omitempty"`
	TailEnd       *LineEnd         `xml:"a:tailEnd,omitempty"`
	ExtLst        *innerXML        `xml:"a:extLst,omitempty"`
}

// LineEnd defines the headEnd or the tailEnd element of the line: the end of
// the line (the arrow). The type is the shape of the arrow (ST_LineEndType:
// "none", "triangle", "stealth", "diamond", "oval" or "arrow"), the w and
// the len attributes are the width and the length of the arrow ("sm", "med"
// or "lg"), and the adj attribute is the adjustment of the arrow (in
// thousandths of a percent, ST_FixedPercentage).
type LineEnd struct {
	Type string  `xml:"type,attr"`
	W    *string `xml:"w,attr,omitempty"`
	Len  *string `xml:"len,attr,omitempty"`
	Adj  *int    `xml:"adj,attr,omitempty"`
}

// PresetDash defines the preset dash style (a:prstDash) element of the line.
type PresetDash struct {
	Val string `xml:"val,attr"`
}

type encodeTextBody struct {
	BodyProperties *encodeBodyProperties `xml:"a:bodyPr"`
	ListStyle      *struct{}             `xml:"a:lstStyle,omitempty"`
	Paragraph      []encodeParagraph     `xml:"a:p"`
}

type encodeBodyProperties struct {
	AnchorCtr        *int                  `xml:"anchorCtr,attr,omitempty"`
	Anchor           *string               `xml:"anchor,attr,omitempty"`
	BIns             *int                  `xml:"bIns,attr,omitempty"`
	LIns             *int                  `xml:"lIns,attr,omitempty"`
	SpcFirstLastPara *int                  `xml:"spcFirstLastPara,attr,omitempty"`
	RIns             *int                  `xml:"rIns,attr,omitempty"`
	Wrap             *string               `xml:"wrap,attr,omitempty"`
	TIns             *int                  `xml:"tIns,attr,omitempty"`
	Rot              *int                  `xml:"rot,attr,omitempty"`
	Vert             *string               `xml:"vert,attr,omitempty"`
	NumCol           *int                  `xml:"numCol,attr,omitempty"`
	SpcCol           *int                  `xml:"spcCol,attr,omitempty"`
	RTL              *int                  `xml:"rtl,attr,omitempty"`
	FontAlgn         *string               `xml:"fontAlgn,attr,omitempty"`
	Upright          *int                  `xml:"upright,attr,omitempty"`
	CompatLnSpc      *int                  `xml:"compatLnSpc,attr,omitempty"`
	ForceAA          *int                  `xml:"forceAA,attr,omitempty"`
	NlStop           *int                  `xml:"nlStop,attr,omitempty"`
	PresetTextWarp   *encodePresetTextWarp `xml:"a:prstTxWarp,omitempty"`
	NormAutofit      *encodeNormAutofit    `xml:"a:normAutofit,omitempty"`
	SpAutoFit        *struct{}             `xml:"a:spAutoFit,omitempty"`
	NoAutofit        *NoAutofit            `xml:"a:noAutofit,omitempty"`
	Scene3D          *innerXML             `xml:"a:scene3d,omitempty"`
	Shape3D          *innerXML             `xml:"a:sp3d,omitempty"`
	FlatTx           *struct{}             `xml:"a:flatTx,omitempty"`
	ExtLst           *innerXML             `xml:"a:extLst,omitempty"`
}

// encodeNormAutofit directly maps the normAutofit element of the text body
// properties.
type encodeNormAutofit struct {
	FontScale              *int  `xml:"fontScale,attr,omitempty"`
	LineSpacingReduction   *int  `xml:"lnSpcReduction,attr,omitempty"`
	SpacingBeforeReduction *int  `xml:"spcBefReduction,attr,omitempty"`
	SpacingAfterReduction  *int  `xml:"spcAftReduction,attr,omitempty"`
	EastAsian              *Font `xml:"a:ea,omitempty"`
}

// NormAutofit directly maps the normAutofit element of the text body
// properties.
type NormAutofit struct {
	FontScale              *int  `xml:"fontScale,attr,omitempty"`
	LineSpacingReduction   *int  `xml:"lnSpcReduction,attr,omitempty"`
	SpacingBeforeReduction *int  `xml:"spcBefReduction,attr,omitempty"`
	SpacingAfterReduction  *int  `xml:"spcAftReduction,attr,omitempty"`
	EastAsian              *Font `xml:"ea,omitempty"`
}

type encodeParagraph struct {
	ParagraphProperties       *encodeParagraphProperties `xml:"a:pPr,omitempty"`
	Runs                      []encodeRuns               `xml:"a:r"`
	Breaks                    []encodeBr                 `xml:"a:br"`
	Field                     []encodeField              `xml:"a:fld"`
	EndParagraphRunProperties *encodeRunProperties       `xml:"a:endParaRPr,omitempty"`
	paragraphOrder            []paragraphOrderEntry
}

// MarshalXML writes the paragraph, keeping the document order of the runs,
// the line breaks and the fields, so the text of a modified shape is
// preserved on save. The element names are written with the literal
// prefixes, the same way the struct tags of the slide do it.
func (p encodeParagraph) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	start.Name = xml.Name{Local: "a:p"}
	if err := e.EncodeToken(start); err != nil {
		return err
	}

	if p.ParagraphProperties != nil {
		if err := e.EncodeElement(p.ParagraphProperties, xml.StartElement{
			Name: xml.Name{Local: "a:pPr"},
		}); err != nil {
			return err
		}
	}

	emit := func(name string, v interface{}) error {
		return e.EncodeElement(v, xml.StartElement{Name: xml.Name{Local: name}})
	}

	if len(p.paragraphOrder) == 0 {
		// the document order is not recorded: the children are emitted as
		// blocks in the struct field order
		for i := range p.Runs {
			if err := emit("a:r", &p.Runs[i]); err != nil {
				return err
			}
		}
		for i := range p.Breaks {
			if err := emit("a:br", &p.Breaks[i]); err != nil {
				return err
			}
		}
		for i := range p.Field {
			if err := emit("a:fld", &p.Field[i]); err != nil {
				return err
			}
		}
	} else {
		for i := range p.paragraphOrder {
			entry := &p.paragraphOrder[i]
			switch entry.kind {
			case paragraphOrderRun:
				if err := emit("a:r", &p.Runs[entry.index]); err != nil {
					return err
				}
			case paragraphOrderBr:
				if err := emit("a:br", &p.Breaks[entry.index]); err != nil {
					return err
				}
			case paragraphOrderField:
				if err := emit("a:fld", &p.Field[entry.index]); err != nil {
					return err
				}
			}
		}
	}

	if p.EndParagraphRunProperties != nil {
		if err := e.EncodeElement(p.EndParagraphRunProperties, xml.StartElement{
			Name: xml.Name{Local: "a:endParaRPr"},
		}); err != nil {
			return err
		}
	}

	return e.EncodeToken(xml.EndElement{Name: start.Name})
}

// Br defines the line break (a:br) element of the paragraph.
type encodeBr struct {
	RunProperties *encodeRunProperties `xml:"a:rPr,omitempty"`
}

// encodeField directly maps the fld element of the paragraph (the field,
// for example the slide number field).
type encodeField struct {
	ID            string               `xml:"id,attr"`
	Type          string               `xml:"type,attr"`
	RunProperties *encodeRunProperties `xml:"a:rPr,omitempty"`
	Text          string               `xml:"a:t"`
}

// encodeParagraphProperties directly maps the pPr element of the paragraph,
// for the serialize on save.
type encodeParagraphProperties struct {
	Indent              *int                    `xml:"indent,attr,omitempty"`
	Lvl                 *int                    `xml:"lvl,attr,omitempty"`
	MarL                *int                    `xml:"marL,attr,omitempty"`
	RTL                 *int                    `xml:"rtl,attr,omitempty"`
	Align               *string                 `xml:"algn,attr,omitempty"`
	DefTabSz            *int                    `xml:"defTabSz,attr,omitempty"`
	EaLnBrk             *int                    `xml:"eaLnBrk,attr,omitempty"`
	FontAlgn            *string                 `xml:"fontAlgn,attr,omitempty"`
	LatinLnBrk          *int                    `xml:"latinLnBrk,attr,omitempty"`
	HangPunct           *int                    `xml:"hangPunct,attr,omitempty"`
	LineSpacing         *encodeLineSpacing      `xml:"a:lnSpc,omitempty"`
	SpacingBefore       *encodeSpacingChange    `xml:"a:spcBef,omitempty"`
	SpacingAfter        *encodeSpacingChange    `xml:"a:spcAft,omitempty"`
	BulletColorFromText *TextNoFillProps        `xml:"a:buClrTx,omitempty"`
	BulletColor         *innerXML               `xml:"a:buClr,omitempty"`
	BulletSizeFromText  *TextNoFillProps        `xml:"a:buSzTx,omitempty"`
	BulletSizePercent   *BulletSizePercent      `xml:"a:buSzPct,omitempty"`
	BulletSizePoints    *BulletSizePoints       `xml:"a:buSzPts,omitempty"`
	BulletFontFromText  *TextNoFillProps        `xml:"a:buFontTx,omitempty"`
	BulletFont          *encodeBulletFont       `xml:"a:buFont,omitempty"`
	BulletNone          *struct{}               `xml:"a:buNone,omitempty"`
	BulletAutoNumber    *encodeBulletAutoNumber `xml:"a:buAutoNum,omitempty"`
	BulletCharacter     *encodeBulletCharacter  `xml:"a:buChar,omitempty"`
	BulletImage         *innerXML               `xml:"a:buBlip,omitempty"`
	TabList             *encodeTabList          `xml:"a:tabLst,omitempty"`
	DefRunProperties    *encodeRunProperties    `xml:"a:defRPr,omitempty"`
	ExtLst              *innerXML               `xml:"a:extLst,omitempty"`
}

// TextNoFillProps defines the boolean element of the paragraph properties
// (the buClrTx, the buSzTx or the buFontTx element) or of the run properties
// (the uLnTx or the uFillTx element): the property is taken from the text of
// the paragraph (the value of the text style) when the val attribute (0 or
// 1) is absent.
type TextNoFillProps struct {
	Val *int `xml:"val,attr,omitempty"`
}

// BulletSizePercent defines the buSzPct element of the paragraph properties:
// the size of the bullet in a percentage of the font size of the text (the
// val attribute, in thousandths of a percent, 100000 is the default 100%).
type BulletSizePercent struct {
	Val *int `xml:"val,attr,omitempty"`
}

// BulletSizePoints defines the buSzPts element of the paragraph properties:
// the size of the bullet in points (the spcPts attribute, in 1/100th of a
// point).
type BulletSizePoints struct {
	Spacing *int `xml:"spcPts,attr,omitempty"`
}

// BulletFont defines the a:buFont element of the paragraph properties: the
// typeface of the bullet character.
type encodeBulletFont struct {
	Typeface string `xml:"typeface,attr,omitempty"`
}

// BulletCharacter defines the a:buChar element of the paragraph properties: the
// character used as the bullet.
type encodeBulletCharacter struct {
	Char string `xml:"char,attr,omitempty"`
}

// encodeBulletAutoNumber directly maps the buAutoNum element of the
// paragraph properties (the auto numbering of the paragraph).
type encodeBulletAutoNumber struct {
	Type    string `xml:"type,attr"`
	StartAt *int   `xml:"startAt,attr,omitempty"`
}

// TabStop defines the tab element of the tab list (a:tabLst) of the
// paragraph properties: the tab stop of the paragraph. The pos attribute is
// the position of the tab stop (in EMU, from the left margin of the text
// body), the algn attribute is the alignment of the text at the tab stop
// ("l", "ctr" or "r"), the led attribute is the leader between the text and
// the tab stop ("l" (none), "dot", "hyphen", "middleDot" or "underscore"),
// and the ledSz attribute is the size of the leader (in 1/100th of a
// point).
type TabStop struct {
	Pos   *int    `xml:"pos,attr,omitempty"`
	Algn  *string `xml:"algn,attr,omitempty"`
	Led   *string `xml:"led,attr,omitempty"`
	LedSz *int    `xml:"ledSz,attr,omitempty"`
}

// TabList defines the tab list (a:tabLst) element of the paragraph
// properties: the tab stops of the paragraph.
type encodeTabList struct {
	Tabs []TabStop `xml:"a:tab"`
}

// SpacingChange defines the spacing before (a:spcBef) or spacing after
// (a:spcAft) element of the paragraph properties.
type encodeSpacingChange struct {
	SpacingPercent *SpacingPercent `xml:"a:spcPct,omitempty"`
	SpacingPts     *SpacingPts     `xml:"a:spcPts,omitempty"`
}

// textStyle directly maps the titleStyle, the bodyStyle or the otherStyle
// element of the text styles of the slide master part.
type textStyle struct {
	DefaultParagraphProperties *encodeParagraphProperties `xml:"a:defPPr,omitempty"`
	Lvl1                       *encodeParagraphProperties `xml:"a:lvl1pPr,omitempty"`
	Lvl2                       *encodeParagraphProperties `xml:"a:lvl2pPr,omitempty"`
	Lvl3                       *encodeParagraphProperties `xml:"a:lvl3pPr,omitempty"`
	Lvl4                       *encodeParagraphProperties `xml:"a:lvl4pPr,omitempty"`
	Lvl5                       *encodeParagraphProperties `xml:"a:lvl5pPr,omitempty"`
	Lvl6                       *encodeParagraphProperties `xml:"a:lvl6pPr,omitempty"`
	Lvl7                       *encodeParagraphProperties `xml:"a:lvl7pPr,omitempty"`
	Lvl8                       *encodeParagraphProperties `xml:"a:lvl8pPr,omitempty"`
	Lvl9                       *encodeParagraphProperties `xml:"a:lvl9pPr,omitempty"`
}

// textStylesPart directly maps the txStyles element of the slide master
// part.
type textStylesPart struct {
	TitleStyle *textStyle `xml:"p:titleStyle,omitempty"`
	BodyStyle  *textStyle `xml:"p:bodyStyle,omitempty"`
	OtherStyle *textStyle `xml:"p:otherStyle,omitempty"`
}

type encodeRuns struct {
	RunProperties *encodeRunProperties `xml:"a:rPr,omitempty"`
	Text          string               `xml:"a:t"`
}

type encodeRunProperties struct {
	Bold               *int             `xml:"b,attr,omitempty"`
	Italic             *int             `xml:"i,attr,omitempty"`
	Lang               string           `xml:"lang,attr,omitempty"`
	Size               *int             `xml:"sz,attr,omitempty"`
	Space              *int             `xml:"spc,attr,omitempty"`
	Strike             string           `xml:"strike,attr,omitempty"`
	Dirty              *XMLBool         `xml:"dirty,attr,omitempty"`
	Err                *XMLBool         `xml:"err,attr,omitempty"`
	Kumimoji           *int             `xml:"kumimoji,attr,omitempty"`
	Underline          *string          `xml:"u,attr,omitempty"`
	Kern               *int             `xml:"kern,attr,omitempty"`
	Cap                *string          `xml:"cap,attr,omitempty"`
	Baseline           *int             `xml:"baseline,attr,omitempty"`
	NoProof            *int             `xml:"noProof,attr,omitempty"`
	SmtClean           *int             `xml:"smtClean,attr,omitempty"`
	Rtl                *int             `xml:"rtl,attr,omitempty"`
	NormalizeH         *int             `xml:"normalizeH,attr,omitempty"`
	Line               *encodeLine      `xml:"a:ln,omitempty"`
	NoFill             *NoFill          `xml:"a:noFill,omitempty"`
	SolidFill          *encodeSolidFill `xml:"a:solidFill,omitempty"`
	GradientFill       *GradientFill    `xml:"a:gradFill,omitempty"`
	BlipFill           *innerXML        `xml:"a:blipFill,omitempty"`
	PatternedFill      *PatternedFill   `xml:"a:pattFill,omitempty"`
	GroupFill          *innerXML        `xml:"a:grpFill,omitempty"`
	EffectList         *innerXML        `xml:"a:effectLst,omitempty"`
	EffectDag          *innerXML        `xml:"a:effectDag,omitempty"`
	Highlight          *innerXML        `xml:"a:highlight,omitempty"`
	UnderlineLineTx    *TextNoFillProps `xml:"a:uLnTx,omitempty"`
	UnderlineLine      *UnderlineLine   `xml:"a:uLn,omitempty"`
	UnderlineFillTx    *TextNoFillProps `xml:"a:uFillTx,omitempty"`
	UnderlineFill      *innerXML        `xml:"a:uFill,omitempty"`
	Latin              *Font            `xml:"a:latin,omitempty"`
	EastAsian          *Font            `xml:"a:ea,omitempty"`
	ComplexScript      *Font            `xml:"a:cs,omitempty"`
	Symbol             *Font            `xml:"a:sym,omitempty"`
	HyperlinkClick     *encodeHyperlink `xml:"a:hlinkClick,omitempty"`
	HyperlinkMouseOver *encodeHyperlink `xml:"a:hlinkMouseOver,omitempty"`
	RightToLeft        *Font            `xml:"a:rtl,omitempty"`
	ExtLst             *innerXML        `xml:"a:extLst,omitempty"`
}

// encodeSolidFill directly maps the solidFill element, for the serialize on
// save (the color that is not the srgb color is preserved as-is).
type encodeSolidFill struct {
	SolidRGBColor *SolidRGBColor `xml:"a:srgbClr,omitempty"`
	Raw           string         `xml:",innerxml"`
}

type decodeSlide struct {
	mu                     sync.Mutex
	XMLName                xml.Name              `xml:"sld"`
	CommonSlideData        decodeSlideData       `xml:"cSld"`
	ColorMapOverride       *decodeClrMapOverride `xml:"clrMapOvr,omitempty"`
	Transition             *SlideTransition      `xml:"transition,omitempty"`
	Timing                 *innerXML             `xml:"timing,omitempty"`
	AlternateContent       *alternateContent     `xml:"mc:AlternateContent"`
	DecodeAlternateContent *innerXML             `xml:"http://schemas.openxmlformats.org/markup-compatibility/2006 AlternateContent"`
	ExtLst                 *innerXML             `xml:"extLst,omitempty"`
}

// decodeSlideLayout directly maps the sldLayout element of the slide layout
// part: the cSld element is the same as the cSld element of the slide.
type decodeSlideLayout struct {
	XMLName                xml.Name              `xml:"sldLayout"`
	CommonSlideData        decodeSlideData       `xml:"cSld"`
	ColorMapOverride       *decodeClrMapOverride `xml:"clrMapOvr,omitempty"`
	Transition             *SlideTransition      `xml:"transition,omitempty"`
	Timing                 *innerXML             `xml:"timing,omitempty"`
	DecodeAlternateContent *innerXML             `xml:"http://schemas.openxmlformats.org/markup-compatibility/2006 AlternateContent"`
	ExtLst                 *innerXML             `xml:"extLst,omitempty"`
}

// decodeSlideMaster directly maps the sldMaster element of the slide master
// part.
type decodeSlideMaster struct {
	XMLName           xml.Name            `xml:"sldMaster"`
	CommonSlideData   decodeSlideData     `xml:"cSld"`
	ColorMap          *ColorMap           `xml:"clrMap"`
	SlideLayoutIDList *innerXML           `xml:"sldLayoutIdLst"`
	Transition        *SlideTransition    `xml:"transition"`
	Timing            *innerXML           `xml:"timing"`
	HeaderFooter      *decodeHeaderFooter `xml:"hf"`
	TextStyles        *TextStyles         `xml:"txStyles"`
	ExtLst            *innerXML           `xml:"extLst"`
}

// decodeClrMapOverride directly maps the clrMapOvr element of the slide.
type decodeClrMapOverride struct {
	MasterClrMapping *MasterColorMapping `xml:"masterClrMapping,omitempty"`
}

// ColorMap directly maps the clrMap element (CT_ColorMapping) of the
// slide master: the color mapping of the master (the attributes only). The
// values of the color map are the names of the theme scheme colors (the
// "dk1", the "lt1", the "accent1"–"accent6", the "hlink" and the "folHlink"
// names of the theme color scheme).
type ColorMap struct {
	BG1      string `xml:"bg1,attr"`
	BG2      string `xml:"bg2,attr"`
	TX1      string `xml:"tx1,attr"`
	TX2      string `xml:"tx2,attr"`
	Accent1  string `xml:"accent1,attr"`
	Accent2  string `xml:"accent2,attr"`
	Accent3  string `xml:"accent3,attr"`
	Accent4  string `xml:"accent4,attr"`
	Accent5  string `xml:"accent5,attr"`
	Accent6  string `xml:"accent6,attr"`
	HLink    string `xml:"hlink,attr"`
	FolHLink string `xml:"folHlink,attr"`
}

// decodeHeaderFooter directly maps the hf element (CT_HeaderFooter) of the
// slide master (the header footer options, the attributes only).
type decodeHeaderFooter struct {
	Date   string `xml:"dt,attr,omitempty"`
	Footer string `xml:"ftr,attr,omitempty"`
	Header string `xml:"hdr,attr,omitempty"`
}

// TextStyle directly maps the titleStyle, the bodyStyle or the
// otherStyle element of the slide master text styles (p:txStyles): the
// paragraph properties of the text levels of the style (the a:defPPr and
// the a:lvl1pPr–a:lvl9pPr elements, the CT_TextParagraphProperties).
type TextStyle struct {
	DefaultParagraphProperties *ParagraphProperties `xml:"defPPr,omitempty"`
	Lvl1                       *ParagraphProperties `xml:"lvl1pPr,omitempty"`
	Lvl2                       *ParagraphProperties `xml:"lvl2pPr,omitempty"`
	Lvl3                       *ParagraphProperties `xml:"lvl3pPr,omitempty"`
	Lvl4                       *ParagraphProperties `xml:"lvl4pPr,omitempty"`
	Lvl5                       *ParagraphProperties `xml:"lvl5pPr,omitempty"`
	Lvl6                       *ParagraphProperties `xml:"lvl6pPr,omitempty"`
	Lvl7                       *ParagraphProperties `xml:"lvl7pPr,omitempty"`
	Lvl8                       *ParagraphProperties `xml:"lvl8pPr,omitempty"`
	Lvl9                       *ParagraphProperties `xml:"lvl9pPr,omitempty"`
}

// TextStyles directly maps the txStyles element (CT_TextListStyle) of
// the slide master: the text styles of the master (the title style, the
// body style and the other style). The text styles of the master are the
// default paragraph properties of the title, the body and the other text
// of the slides of the master (the styles are inherited by the slides).
type TextStyles struct {
	TitleStyle *TextStyle `xml:"titleStyle,omitempty"`
	BodyStyle  *TextStyle `xml:"bodyStyle,omitempty"`
	OtherStyle *TextStyle `xml:"otherStyle,omitempty"`
}

type decodeSlideData struct {
	Name        string          `xml:"name,attr,omitempty"`
	Background  *Background     `xml:"bg,omitempty"`
	ShapeTree   decodeShapeTree `xml:"spTree"`
	CustDataLst *innerXML       `xml:"custDataLst,omitempty"`
	Controls    *innerXML       `xml:"controls,omitempty"`
	ExtLst      *innerXML       `xml:"extLst,omitempty"`
}

// Background directly maps the bg element of the slide.
type Background struct {
	BGProperties *BGProperties `xml:"bgPr,omitempty"`
	BGRef        *BGRef        `xml:"bgRef,omitempty"`
}

// BGProperties directly maps the bgPr element of the slide background.
type BGProperties struct {
	NoFill        *NoFill        `xml:"noFill,omitempty"`
	SolidFill     *SolidFill     `xml:"solidFill,omitempty"`
	GradientFill  *GradientFill  `xml:"gradFill,omitempty"`
	BlipFill      *innerXML      `xml:"blipFill,omitempty"`
	PatternedFill *PatternedFill `xml:"pattFill,omitempty"`
	GroupFill     *innerXML      `xml:"grpFill,omitempty"`
	EffectList    *innerXML      `xml:"effectLst,omitempty"`
	EffectDag     *innerXML      `xml:"effectDag,omitempty"`
	ExtLst        *innerXML      `xml:"extLst,omitempty"`
}

// decodeShapeTreeChild is a single node of the shape tree in the document
// order. Exactly one of the fields is set.
type decodeShapeTreeChild struct {
	Shape        *decodeShape
	Picture      *decodePicture
	Connector    *decodeConnector
	GraphicFrame *decodeGraphicFrame
	GroupShape   *decodeGroupShape
}

// decodeGroupShape directly maps the grpSp element (the group shape) of the
// shape tree.
type decodeGroupShape struct {
	decodeShapeTree
}

type decodeShapeTree struct {
	NonVisualGroupShapeProperties *decodeNonVisualGroupShapeProperties `xml:"nvGrpSpPr,omitempty"`
	GroupShapeProperties          *decodeGroupShapeProperties          `xml:"grpSpPr,omitempty"`
	Children                      []decodeShapeTreeChild
}

// UnmarshalXML reads the shape tree, keeping the document order of the
// shapes, so the z-order of the slide is preserved when it is modified and
// saved.
func (dst *decodeShapeTree) UnmarshalXML(d *xml.Decoder, start xml.StartElement) error {
	for {
		token, err := d.Token()
		if err != nil {
			return err
		}

		switch t := token.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "nvGrpSpPr":
				nv := new(decodeNonVisualGroupShapeProperties)
				if err := d.DecodeElement(nv, &t); err != nil {
					return err
				}
				dst.NonVisualGroupShapeProperties = nv
			case "grpSpPr":
				gs := new(decodeGroupShapeProperties)
				if err := d.DecodeElement(gs, &t); err != nil {
					return err
				}
				dst.GroupShapeProperties = gs
			case "sp":
				s := new(decodeShape)
				if err := d.DecodeElement(s, &t); err != nil {
					return err
				}
				dst.Children = append(dst.Children, decodeShapeTreeChild{Shape: s})
			case "pic":
				p := new(decodePicture)
				if err := d.DecodeElement(p, &t); err != nil {
					return err
				}
				dst.Children = append(dst.Children, decodeShapeTreeChild{Picture: p})
			case "cxnSp":
				c := new(decodeConnector)
				if err := d.DecodeElement(c, &t); err != nil {
					return err
				}
				dst.Children = append(dst.Children, decodeShapeTreeChild{Connector: c})
			case "graphicFrame":
				gf := new(decodeGraphicFrame)
				if err := d.DecodeElement(gf, &t); err != nil {
					return err
				}
				dst.Children = append(dst.Children, decodeShapeTreeChild{GraphicFrame: gf})
			case "grpSp":
				g := new(decodeGroupShape)
				if err := d.DecodeElement(g, &t); err != nil {
					return err
				}
				dst.Children = append(dst.Children, decodeShapeTreeChild{GroupShape: g})
			default:
				// unknown child of the shape tree (custDataLst, ...): it is
				// not modeled and is not preserved, the same as before
				if err := d.Skip(); err != nil {
					return err
				}
			}
		case xml.EndElement:
			return nil
		}
	}
}

type decodeNonVisualGroupShapeProperties struct {
	CommonNonVisualProperties           *decodeCommonNonVisualProperties     `xml:"cNvPr"`
	CommonNonVisualGroupShapeProperties *CommonNonVisualGroupShapeProperties `xml:"cNvGrpSpPr"`
	NonVisualProperties                 *decodeNonVisualProperties           `xml:"nvPr"`
}

type encodeCommonNonVisualProperties struct {
	ID                 int              `xml:"id,attr"`
	Name               string           `xml:"name,attr"`
	Descrip            string           `xml:"descr,attr,omitempty"`
	Hidden             *int             `xml:"hidden,attr,omitempty"`
	Title              string           `xml:"title,attr,omitempty"`
	HyperlinkClick     *encodeHyperlink `xml:"a:hlinkClick,omitempty"`
	HyperlinkMouseOver *encodeHyperlink `xml:"a:hlinkHover,omitempty"`
	ExtLst             *ExtLst          `xml:"a:extLst,omitempty"`
}

// ExtLst defines the extension list (a:extLst) element of the common
// non-visual properties. Its content (for example the a16:creationId
// extension) is preserved as-is on the round trip.
type ExtLst struct {
	Content string `xml:",innerxml"`
}

// CommonNonVisualGroupShapeProperties defines the common non-visual group
// shape properties (p:cNvGrpSpPr element) of the group shape.
type CommonNonVisualGroupShapeProperties struct{}

type decodeNonVisualProperties struct {
	Ph          *Ph       `xml:"ph,omitempty"`
	CustDataLst *innerXML `xml:"custDataLst,omitempty"`
	ExtLst      *innerXML `xml:"extLst,omitempty"`
}

// Ph directly maps the ph element (the placeholder) of the non-visual
// properties. The type is the type of the placeholder (ST_PlaceholderType),
// the orient is the vertical orientation of the placeholder ("horz" or
// "vert"), the sz is the size of the placeholder (ST_PlaceholderSize:
// "full", "half" or "quarter"), and the idx is the index of the placeholder
// of the layout.
type Ph struct {
	Idx    *int    `xml:"idx,attr,omitempty"`
	Type   *string `xml:"type,attr,omitempty"`
	Orient *string `xml:"orient,attr,omitempty"`
	Sz     *string `xml:"sz,attr,omitempty"`
}

type decodeGroupShapeProperties struct {
	Xfrm *Xfrm `xml:"xfrm"`
}

// Xfrm defines the transform (a:xfrm) element of the shape properties: the
// position and the size of the shape (the off and the ext elements, in EMU,
// from the top-left corner of the slide), the position and the size of the
// children of the shape (the chOff and the chExt elements, for the group
// shape), the rotation of the shape (the rot attribute, in 60000th of a
// degree) and the flip of the shape (the flipH and the flipV attributes).
type Xfrm struct {
	Offset       *Offset  `xml:"off"`
	Extents      *Extents `xml:"ext"`
	ChildOffset  *Offset  `xml:"chOff"`
	ChildExtents *Extents `xml:"chExt"`
	Rot          *int     `xml:"rot,attr,omitempty"`
	FlipH        *int     `xml:"flipH,attr,omitempty"`
	FlipV        *int     `xml:"flipV,attr,omitempty"`
}

// Offset defines the offset (a:off) element of the transform: the position
// of the shape (the x and the y attributes, in EMU, from the top-left
// corner of the slide).
type Offset struct {
	X int `xml:"x,attr"`
	Y int `xml:"y,attr"`
}

// Extents defines the extents (a:ext) element of the transform: the size of
// the shape (the cx and the cy attributes, in EMU).
type Extents struct {
	CX int `xml:"cx,attr"`
	CY int `xml:"cy,attr"`
}

type decodeShape struct {
	NonVisualShapeProperties *decodeNonVisualShapeProperties `xml:"nvSpPr"`
	ShapeProperties          *ShapeProperties                `xml:"spPr"`
	Style                    *innerXML                       `xml:"style,omitempty"`
	TextBody                 *TextBody                       `xml:"txBody,omitempty"`
}

// decodePicture directly maps the pic element in the shape tree.
type decodePicture struct {
	NonVisualPictureProperties *decodeNonVisualPictureProperties `xml:"nvPicPr"`
	BlipFill                   *decodeBlipFill                   `xml:"blipFill"`
	ShapeProperties            *ShapeProperties                  `xml:"spPr"`
}

// decodeNonVisualPictureProperties directly maps the nvPicPr element of the
// picture.
type decodeNonVisualPictureProperties struct {
	CommonNonVisualProperties        *decodeCommonNonVisualProperties        `xml:"cNvPr"`
	CommonNonVisualPictureProperties *decodeCommonNonVisualPictureProperties `xml:"cNvPicPr"`
	NonVisualProperties              *decodeNonVisualProperties              `xml:"nvPr"`
}

// decodeCommonNonVisualPictureProperties directly maps the cNvPicPr element
// of the picture.
type decodeCommonNonVisualPictureProperties struct {
	PreferRelativeResize *int            `xml:"preferRelativeResize,attr,omitempty"`
	PicLocks             *decodePicLocks `xml:"picLocks,omitempty"`
}

// decodePicLocks directly maps the picLocks element of the cNvPicPr element
// of the picture.
type decodePicLocks struct {
	NoChangeAspect *XMLBool `xml:"noChangeAspect,attr,omitempty"`
}

// decodeConnector directly maps the cxnSp element in the shape tree.
type decodeConnector struct {
	NonVisualConnectorProperties *decodeNonVisualConnectorProperties `xml:"nvCxnSpPr"`
	ShapeProperties              *ShapeProperties                    `xml:"spPr"`
}

// decodeNonVisualConnectorProperties directly maps the nvCxnSpPr element of
// the connector.
type decodeNonVisualConnectorProperties struct {
	CommonNonVisualProperties          *decodeCommonNonVisualProperties    `xml:"cNvPr"`
	CommonNonVisualConnectorProperties *CommonNonVisualConnectorProperties `xml:"cNvCxnSpPr"`
	NonVisualProperties                *decodeNonVisualProperties          `xml:"nvPr"`
}

// decodeCommonNonVisualProperties directly maps the cNvPr element of the
// non-visual properties.
type decodeCommonNonVisualProperties struct {
	ID                 int        `xml:"id,attr"`
	Name               string     `xml:"name,attr"`
	Descrip            string     `xml:"descr,attr,omitempty"`
	Hidden             *int       `xml:"hidden,attr,omitempty"`
	Title              string     `xml:"title,attr,omitempty"`
	HyperlinkClick     *Hyperlink `xml:"hlinkClick,omitempty"`
	HyperlinkMouseOver *Hyperlink `xml:"hlinkHover,omitempty"`
	ExtLst             *innerXML  `xml:"extLst,omitempty"`
}

// decodeBlipFill directly maps the blipFill element of the picture.
type decodeBlipFill struct {
	Blip    *decodeBlip    `xml:"blip"`
	SrcRect *SrcRect       `xml:"srcRect,omitempty"`
	Stretch *decodeStretch `xml:"stretch"`
}

// decodeBlip directly maps the blip element of the blip fill.
type decodeBlip struct {
	Embed       string       `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships embed,attr"`
	AlphaModFix *AlphaModFix `xml:"alphaModFix,omitempty"`
}

// decodeStretch directly maps the stretch element of the blip fill.
type decodeStretch struct {
	FillRect *FillRect `xml:"fillRect"`
}

type decodeNonVisualShapeProperties struct {
	CommonNonVisualProperties      *decodeCommonNonVisualProperties      `xml:"cNvPr"`
	CommonNonVisualShapeProperties *decodeCommonNonVisualShapeProperties `xml:"cNvSpPr"`
	NonVisualProperties            *decodeNonVisualProperties            `xml:"nvPr"`
}

type decodeCommonNonVisualShapeProperties struct {
	TxBox      *bool       `xml:"txBox,attr,omitempty"`
	ShapeLocks *ShapeLocks `xml:"spLocks,omitempty"`
}

// ShapeLocks defines the shape locks (a:spLocks) element of the common
// non-visual shape properties: the locks of the shape. The noGrp attribute
// keeps the shape from being grouped.
type ShapeLocks struct {
	NoGroup *int `xml:"noGrp,attr,omitempty"`
}

// ShapeProperties defines the properties of the shape (a:spPr element) of
// the shape, of the picture or of the connector: the transform of the shape
// (the position and the size), the geometry of the shape (the custom
// geometry, preserved as-is, or the preset geometry), the fill of the shape
// (the no fill, the solid fill, the gradient fill, the patterned fill or the
// group fill) and the line of the shape. The fills that are not the srgb
// color and the effects of the shape are preserved as-is (the raw content of
// the element) on the round trip.
type ShapeProperties struct {
	Xfrm           *Xfrm           `xml:"xfrm"`
	CustomGeometry *innerXML       `xml:"custGeom,omitempty"`
	PresetGeometry *PresetGeometry `xml:"prstGeom,omitempty"`
	NoFill         *NoFill         `xml:"noFill,omitempty"`
	SolidFill      *SolidFill      `xml:"solidFill,omitempty"`
	GradientFill   *GradientFill   `xml:"gradFill,omitempty"`
	BlipFill       *innerXML       `xml:"blipFill,omitempty"`
	PatternedFill  *PatternedFill  `xml:"pattFill,omitempty"`
	GroupFill      *innerXML       `xml:"grpFill,omitempty"`
	Ln             *Line           `xml:"ln,omitempty"`
	EffectList     *innerXML       `xml:"effectLst,omitempty"`
	EffectDag      *innerXML       `xml:"effectDag,omitempty"`
	Scene3D        *innerXML       `xml:"scene3d,omitempty"`
	Shape3D        *innerXML       `xml:"sp3d,omitempty"`
	ExtLst         *innerXML       `xml:"extLst,omitempty"`
}

// NoFill directly maps the noFill element of the shape properties or of the
// line: the shape or the line has no fill.
type NoFill struct{}

// PresetGeometry defines the preset geometry (a:prstGeom) element of the
// shape properties: the preset of the geometry (the prst attribute, for
// example "rect", "roundRect" or "ellipse", the ST_ShapeType value) and the
// adjustments of the preset (the a:avLst element).
type PresetGeometry struct {
	Preset          string           `xml:"prst,attr"`
	AdjustValueList *AdjustValueList `xml:"avLst"`
}

// AdjustValueList defines the adjust value list (a:avLst) element: the
// adjustments of the preset geometry or the preset text warp.
type encodeAdjustValueList struct {
	AdjustValues []AdjustValue `xml:"a:gd"`
}

// AdjustValueList directly maps the avLst element.
type AdjustValueList struct {
	AdjustValues []AdjustValue `xml:"gd"`
}

// AdjustValue defines an adjust value (a:gd) element of the adjust value
// list: the name of the adjustment (the name attribute) and the formula of
// the adjustment (the fmla attribute).
type AdjustValue struct {
	Name    string `xml:"name,attr"`
	Formula string `xml:"fmla,attr"`
}

// PresetTextWarp directly maps the prstTxWarp element of the text body
// properties: the text effect (the curved or the arched text).
type PresetTextWarp struct {
	Preset          string           `xml:"prst,attr"`
	AdjustValueList *AdjustValueList `xml:"avLst"`
}

// Line directly maps the ln element of the shape properties: the line
// of the shape. The fill of the line, the dash style, the join of the line
// (the round, the bevel or the miter element, exactly one) and the ends of
// the line (the arrows) are in the order of the schema, the colors that are
// not the srgb color are preserved as-is (the raw content of the element).
type Line struct {
	Width         *int           `xml:"w,attr,omitempty"`
	Cap           *string        `xml:"cap,attr,omitempty"`
	Compound      *string        `xml:"cmpd,attr,omitempty"`
	Align         *string        `xml:"algn,attr,omitempty"`
	NoFill        *NoFill        `xml:"noFill,omitempty"`
	SolidFill     *SolidFill     `xml:"solidFill,omitempty"`
	GradientFill  *GradientFill  `xml:"gradFill,omitempty"`
	PatternedFill *PatternedFill `xml:"pattFill,omitempty"`
	GroupFill     *innerXML      `xml:"grpFill,omitempty"`
	PresetDash    *PresetDash    `xml:"prstDash,omitempty"`
	CustDash      *innerXML      `xml:"custDash,omitempty"`
	Round         *struct{}      `xml:"round,omitempty"`
	Bevel         *struct{}      `xml:"bevel,omitempty"`
	Miter         *struct{}      `xml:"miter,omitempty"`
	HeadEnd       *LineEnd       `xml:"headEnd,omitempty"`
	TailEnd       *LineEnd       `xml:"tailEnd,omitempty"`
	ExtLst        *innerXML      `xml:"extLst,omitempty"`
}

// TextBody defines the text body (a:txBody) element of the shape, of the
// picture, of the connector or of the cell of the table: the properties of
// the text body (the a:bodyPr element, the insets, the anchor, the wrap and
// the autofit), the list style of the text body (the a:lstStyle element,
// preserved as-is) and the paragraphs of the text body (the a:p elements, in
// the document order of the paragraphs).
type TextBody struct {
	BodyProperties *BodyProperties `xml:"bodyPr"`
	ListStyle      *struct{}       `xml:"lstStyle,omitempty"`
	Paragraph      []Paragraph     `xml:"p"`
}

// BodyProperties defines the properties of the text body (a:bodyPr element)
// of the text body: the insets of the text body (the lIns, the rIns, the
// tIns and the bIns attributes, in EMU), the anchor of the text (the anchor
// attribute: "t", "ctr" or "b"), the wrap of the text (the wrap attribute:
// "none" or "square"), the rotation of the text (the rot attribute), the
// vertical orientation of the text (the vert attribute), the number of the
// columns (the numCol attribute) and the autofit of the text (the
// a:normAutofit, the a:spAutoFit or the a:noAutofit element).
type BodyProperties struct {
	AnchorCtr        *int            `xml:"anchorCtr,attr,omitempty"`
	Anchor           *string         `xml:"anchor,attr,omitempty"`
	BIns             *int            `xml:"bIns,attr,omitempty"`
	LIns             *int            `xml:"lIns,attr,omitempty"`
	SpcFirstLastPara *int            `xml:"spcFirstLastPara,attr,omitempty"`
	RIns             *int            `xml:"rIns,attr,omitempty"`
	Wrap             *string         `xml:"wrap,attr,omitempty"`
	TIns             *int            `xml:"tIns,attr,omitempty"`
	Rot              *int            `xml:"rot,attr,omitempty"`
	Vert             *string         `xml:"vert,attr,omitempty"`
	NumCol           *int            `xml:"numCol,attr,omitempty"`
	SpcCol           *int            `xml:"spcCol,attr,omitempty"`
	RTL              *int            `xml:"rtl,attr,omitempty"`
	FontAlgn         *string         `xml:"fontAlgn,attr,omitempty"`
	Upright          *int            `xml:"upright,attr,omitempty"`
	CompatLnSpc      *int            `xml:"compatLnSpc,attr,omitempty"`
	ForceAA          *int            `xml:"forceAA,attr,omitempty"`
	NlStop           *int            `xml:"nlStop,attr,omitempty"`
	PresetTextWarp   *PresetTextWarp `xml:"prstTxWarp,omitempty"`
	NormAutofit      *NormAutofit    `xml:"normAutofit,omitempty"`
	SpAutoFit        *struct{}       `xml:"spAutoFit,omitempty"`
	NoAutofit        *NoAutofit      `xml:"noAutofit,omitempty"`
	Scene3D          *innerXML       `xml:"scene3d,omitempty"`
	Shape3D          *innerXML       `xml:"sp3d,omitempty"`
	FlatTx           *struct{}       `xml:"flatTx,omitempty"`
	ExtLst           *innerXML       `xml:"extLst,omitempty"`
}

// NoAutofit defines the no autofit (a:noAutofit) element of the text body
// properties: the text does not fit the shape and is not resized.
type NoAutofit struct{}

// paragraphOrderKind is the kind of a child of the paragraph.
type paragraphOrderKind int

const (
	paragraphOrderRun paragraphOrderKind = iota
	paragraphOrderBr
	paragraphOrderField
)

// paragraphOrderEntry is one entry of the document order of the paragraph
// children: the kind of the child and the index of the element.
type paragraphOrderEntry struct {
	kind  paragraphOrderKind
	index int
}

// Paragraph directly maps the p element of the text body: the
// paragraph properties, the runs, the line breaks (a:br) and the fields
// (a:fld, for example the slide number field) in the document order, and the
// end paragraph run properties.
type Paragraph struct {
	ParagraphProperties       *ParagraphProperties `xml:"pPr,omitempty"`
	Runs                      []Runs               `xml:"r"`
	Breaks                    []Br                 `xml:"br"`
	Field                     []Field              `xml:"fld"`
	EndParagraphRunProperties *RunProperties       `xml:"endParaRPr,omitempty"`
	// paragraphOrder is the document order of the children (the runs, the
	// line breaks and the fields) of the paragraph, the same way the shape
	// tree keeps the document order of the shapes; when it is empty (the
	// paragraph is built by the caller) the children are emitted as blocks
	// in the field order: the runs, then the line breaks, then the fields
	paragraphOrder []paragraphOrderEntry
}

// UnmarshalXML reads the paragraph element, keeping the document order of
// the runs, the line breaks and the fields, so the text of a modified shape
// is preserved on save.
func (dst *Paragraph) UnmarshalXML(d *xml.Decoder, start xml.StartElement) error {
	for {
		token, err := d.Token()
		if err != nil {
			return err
		}

		switch t := token.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "pPr":
				pPr := new(ParagraphProperties)
				if err := d.DecodeElement(pPr, &t); err != nil {
					return err
				}
				dst.ParagraphProperties = pPr
			case "r":
				run := new(Runs)
				if err := d.DecodeElement(run, &t); err != nil {
					return err
				}
				dst.Runs = append(dst.Runs, *run)
				dst.paragraphOrder = append(dst.paragraphOrder, paragraphOrderEntry{kind: paragraphOrderRun, index: len(dst.Runs) - 1})
			case "br":
				br := new(Br)
				if err := d.DecodeElement(br, &t); err != nil {
					return err
				}
				dst.Breaks = append(dst.Breaks, *br)
				dst.paragraphOrder = append(dst.paragraphOrder, paragraphOrderEntry{kind: paragraphOrderBr, index: len(dst.Breaks) - 1})
			case "fld":
				fld := new(Field)
				if err := d.DecodeElement(fld, &t); err != nil {
					return err
				}
				dst.Field = append(dst.Field, *fld)
				dst.paragraphOrder = append(dst.paragraphOrder, paragraphOrderEntry{kind: paragraphOrderField, index: len(dst.Field) - 1})
			case "endParaRPr":
				rp := new(RunProperties)
				if err := d.DecodeElement(rp, &t); err != nil {
					return err
				}
				dst.EndParagraphRunProperties = rp
			default:
				// unknown child of the paragraph: it is not modeled and is
				// not preserved, the same as before
				if err := d.Skip(); err != nil {
					return err
				}
			}
		case xml.EndElement:
			return nil
		}
	}
}

// TextRunKind is the kind of a text run of the paragraph: the kind of the
// child (the run, the line break or the field) of the a:p element.
type TextRunKind int

const (
	// TextRunText is the text run (a:r) of the paragraph.
	TextRunText TextRunKind = iota
	// TextRunBreak is the line break (a:br) of the paragraph: the break of
	// the text within the paragraph, not the end of the paragraph.
	TextRunBreak
	// TextRunField is the field (a:fld) of the paragraph, for example the
	// slide number field.
	TextRunField
)

// TextRun is one text run of the paragraph (a child of the a:p element):
// the kind of the run and the element itself (the run a:r, the line break
// a:br or the field a:fld). Exactly one of the Run, Break or Field fields
// is filled in, depending on the kind.
type TextRun struct {
	Kind  TextRunKind
	Run   Runs
	Break Br
	Field Field
}

// TextRuns provides a function to get the text runs of the paragraph (the
// runs a:r, the line breaks a:br and the fields a:fld) in the document
// order of the paragraph: the position of a line break (between which
// runs) is the index of the break in the returned slice, and the run
// properties (the formatting) of each element are returned with it. When
// the document order is not recorded (the paragraph is built by the caller)
// the text runs are returned as blocks: the runs, then the line breaks,
// then the fields (the same order the paragraph is serialized).
func (p Paragraph) TextRuns() []TextRun {
	order := p.paragraphOrderEntries()
	runs := make([]TextRun, 0, len(order))
	for _, entry := range order {
		switch entry.kind {
		case paragraphOrderRun:
			runs = append(runs, TextRun{Kind: TextRunText, Run: p.Runs[entry.index]})
		case paragraphOrderBr:
			runs = append(runs, TextRun{Kind: TextRunBreak, Break: p.Breaks[entry.index]})
		case paragraphOrderField:
			runs = append(runs, TextRun{Kind: TextRunField, Field: p.Field[entry.index]})
		}
	}

	return runs
}

// paragraphOrderEntries returns the document order of the children of the
// paragraph, or the block order when the document order is not recorded.
func (p Paragraph) paragraphOrderEntries() []paragraphOrderEntry {
	if len(p.paragraphOrder) > 0 {
		return p.paragraphOrder
	}

	order := make([]paragraphOrderEntry, 0, len(p.Runs)+len(p.Breaks)+len(p.Field))
	for i := range p.Runs {
		order = append(order, paragraphOrderEntry{kind: paragraphOrderRun, index: i})
	}
	for i := range p.Breaks {
		order = append(order, paragraphOrderEntry{kind: paragraphOrderBr, index: i})
	}
	for i := range p.Field {
		order = append(order, paragraphOrderEntry{kind: paragraphOrderField, index: i})
	}

	return order
}

// Br directly maps the br element of the paragraph: the line break.
type Br struct {
	RunProperties *RunProperties `xml:"rPr,omitempty"`
}

// Field directly maps the fld element of the paragraph: the field,
// for example the slide number field (the type "slidenum"). The id of the
// field is a GUID, the type is the type of the field (ST_TextField), and the
// text is the cached value of the field updated by PowerPoint.
type Field struct {
	ID            string         `xml:"id,attr"`
	Type          string         `xml:"type,attr"`
	RunProperties *RunProperties `xml:"rPr,omitempty"`
	Text          string         `xml:"t"`
}

// FieldSlideNumber is the value of the type attribute of the field (a:fld)
// element: the field shows the number of the slide in which it is placed,
// updated by PowerPoint.
const FieldSlideNumber = "slidenum"

// NewSlideNumberField provides a function to create the slide number field
// (the a:fld element of the type "slidenum") of the paragraph. The id of the
// field is a new random GUID, the text is the cached value shown before the
// field is updated by PowerPoint.
//
// The field is the manual (custom) way to show the slide number: it is
// placed into the text of a single slide (for example into a text box
// created by CreateShape and SetShapeTextBody), so the number appears only
// on that slide and is not connected to the slide layouts — the new slides
// have no such text box. The standard mechanism of the slide number of the
// presentation (the number on all the slides, including the new ones, the
// same as the "Insert > Slide number" dialog of PowerPoint) is the slide
// number placeholder of the slide layouts — see SetSlideNumbers.
func NewSlideNumberField() Field {
	return Field{
		ID:            newGUID(),
		Type:          FieldSlideNumber,
		RunProperties: &RunProperties{Lang: "en-US"},
		Text:          "1",
	}
}

// newGUID provides a function to generate a random GUID (version 4) in the
// upper-case braced form, the form the field ids of PowerPoint use (no
// external dependency is added for it).
func newGUID() string {
	b := make([]byte, 16)
	_, _ = crand.Read(b)
	b[6] = (b[6] & 0x0f) | 0x40
	b[8] = (b[8] & 0x3f) | 0x80
	return fmt.Sprintf("{%X-%X-%X-%X-%X}", b[0:4], b[4:6], b[6:8], b[8:10], b[10:16])
}

// ParagraphProperties directly maps the pPr element of the paragraph.
// The children are in the order of the schema, the bullet color that is not
// modeled (the scheme color of the bullet, for example) and the extension
// list are preserved as-is (the raw content of the element).
type ParagraphProperties struct {
	Indent              *int               `xml:"indent,attr,omitempty"`
	Lvl                 *int               `xml:"lvl,attr,omitempty"`
	MarL                *int               `xml:"marL,attr,omitempty"`
	RTL                 *int               `xml:"rtl,attr,omitempty"`
	Align               *string            `xml:"algn,attr,omitempty"`
	DefTabSz            *int               `xml:"defTabSz,attr,omitempty"`
	EaLnBrk             *int               `xml:"eaLnBrk,attr,omitempty"`
	FontAlgn            *string            `xml:"fontAlgn,attr,omitempty"`
	LatinLnBrk          *int               `xml:"latinLnBrk,attr,omitempty"`
	HangPunct           *int               `xml:"hangPunct,attr,omitempty"`
	LineSpacing         *LineSpacing       `xml:"lnSpc,omitempty"`
	SpacingBefore       *SpacingChange     `xml:"spcBef,omitempty"`
	SpacingAfter        *SpacingChange     `xml:"spcAft,omitempty"`
	BulletColorFromText *TextNoFillProps   `xml:"buClrTx,omitempty"`
	BulletColor         *innerXML          `xml:"buClr,omitempty"`
	BulletSizeFromText  *TextNoFillProps   `xml:"buSzTx,omitempty"`
	BulletSizePercent   *BulletSizePercent `xml:"buSzPct,omitempty"`
	BulletSizePoints    *BulletSizePoints  `xml:"buSzPts,omitempty"`
	BulletFontFromText  *TextNoFillProps   `xml:"buFontTx,omitempty"`
	BulletFont          *BulletFont        `xml:"buFont,omitempty"`
	BulletNone          *struct{}          `xml:"buNone,omitempty"`
	BulletAutoNumber    *BulletAutoNumber  `xml:"buAutoNum,omitempty"`
	BulletCharacter     *BulletCharacter   `xml:"buChar,omitempty"`
	BulletImage         *innerXML          `xml:"buBlip,omitempty"`
	TabList             *TabList           `xml:"tabLst,omitempty"`
	DefRunProperties    *RunProperties     `xml:"defRPr,omitempty"`
	ExtLst              *innerXML          `xml:"extLst,omitempty"`
}

// TabList directly maps the tabLst element of the paragraph properties:
// the tab stops of the paragraph.
type TabList struct {
	Tabs []TabStop `xml:"tab"`
}

// BulletFont directly maps the buFont element of the paragraph
// properties: the typeface of the bullet character.
type BulletFont struct {
	Typeface string `xml:"typeface,attr,omitempty"`
}

// BulletCharacter directly maps the buChar element of the paragraph
// properties: the character used as the bullet.
type BulletCharacter struct {
	Char string `xml:"char,attr,omitempty"`
}

// BulletAutoNumber directly maps the buAutoNum element of the paragraph
// properties: the auto numbering of the paragraph (a numbered list).
type BulletAutoNumber struct {
	Type    string `xml:"type,attr"`
	StartAt *int   `xml:"startAt,attr,omitempty"`
}

// LineSpacing directly maps the lnSpc element of the paragraph
// properties: the spacing between the baselines of the lines of the
// paragraph, in a percentage of the single line spacing (the spcPct
// element, in thousandths of a percent) or in points (the spcPts element,
// in 1/100th of a point).
type LineSpacing struct {
	SpacingPercent *SpacingPercent `xml:"spcPct,omitempty"`
	SpacingPts     *SpacingPts     `xml:"spcPts,omitempty"`
}

// SpacingChange directly maps the spcBef or spcAft element of the
// paragraph properties.
type SpacingChange struct {
	SpacingPercent *SpacingPercent `xml:"spcPct,omitempty"`
	SpacingPts     *SpacingPts     `xml:"spcPts,omitempty"`
}

// SpacingPts defines the spacing in points (a:spcPts) element.
type SpacingPts struct {
	Val int `xml:"val,attr"`
}

// encodeLineSpacing directly maps the lnSpc element of the paragraph
// properties (the line spacing).
type encodeLineSpacing struct {
	SpacingPercent *SpacingPercent `xml:"a:spcPct,omitempty"`
	SpacingPts     *SpacingPts     `xml:"a:spcPts,omitempty"`
}

// SpacingPercent defines the spacing in a percentage of the single line
// spacing (a:spcPct) element of the line spacing or of the spacing change:
// the val attribute, in thousandths of a percent (100000 is the default
// 100%).
type SpacingPercent struct {
	Val int `xml:"val,attr"`
}

// Runs defines a run (a:r) element of the paragraph: the text run (the text
// of the run and the properties of the run).
type Runs struct {
	RunProperties *RunProperties `xml:"rPr,omitempty"`
	Text          string         `xml:"t"`
}

// RunProperties directly maps the rPr element of the run, of the line
// break or of the field (and the endParaRPr element of the paragraph). The
// children are in the order of the schema, the colors and the effects that
// are not modeled are preserved as-is (the raw content of the element).
type RunProperties struct {
	Bold               *int             `xml:"b,attr,omitempty"`
	Italic             *int             `xml:"i,attr,omitempty"`
	Lang               string           `xml:"lang,attr,omitempty"`
	Size               *int             `xml:"sz,attr,omitempty"`
	Space              *int             `xml:"spc,attr,omitempty"`
	Strike             string           `xml:"strike,attr,omitempty"`
	Dirty              *XMLBool         `xml:"dirty,attr,omitempty"`
	Err                *XMLBool         `xml:"err,attr,omitempty"`
	Kumimoji           *int             `xml:"kumimoji,attr,omitempty"`
	Underline          *string          `xml:"u,attr,omitempty"`
	Kern               *int             `xml:"kern,attr,omitempty"`
	Cap                *string          `xml:"cap,attr,omitempty"`
	Baseline           *int             `xml:"baseline,attr,omitempty"`
	NoProof            *int             `xml:"noProof,attr,omitempty"`
	SmtClean           *int             `xml:"smtClean,attr,omitempty"`
	Rtl                *int             `xml:"rtl,attr,omitempty"`
	NormalizeH         *int             `xml:"normalizeH,attr,omitempty"`
	Line               *Line            `xml:"ln,omitempty"`
	NoFill             *NoFill          `xml:"noFill,omitempty"`
	SolidFill          *SolidFill       `xml:"solidFill,omitempty"`
	GradientFill       *GradientFill    `xml:"gradFill,omitempty"`
	BlipFill           *innerXML        `xml:"blipFill,omitempty"`
	PatternedFill      *PatternedFill   `xml:"pattFill,omitempty"`
	GroupFill          *innerXML        `xml:"grpFill,omitempty"`
	EffectList         *innerXML        `xml:"effectLst,omitempty"`
	EffectDag          *innerXML        `xml:"effectDag,omitempty"`
	Highlight          *innerXML        `xml:"highlight,omitempty"`
	UnderlineLineTx    *TextNoFillProps `xml:"uLnTx,omitempty"`
	UnderlineLine      *UnderlineLine   `xml:"uLn,omitempty"`
	UnderlineFillTx    *TextNoFillProps `xml:"uFillTx,omitempty"`
	UnderlineFill      *innerXML        `xml:"uFill,omitempty"`
	Latin              *Font            `xml:"latin,omitempty"`
	EastAsian          *Font            `xml:"ea,omitempty"`
	ComplexScript      *Font            `xml:"cs,omitempty"`
	Symbol             *Font            `xml:"sym,omitempty"`
	HyperlinkClick     *Hyperlink       `xml:"hlinkClick,omitempty"`
	HyperlinkMouseOver *Hyperlink       `xml:"hlinkMouseOver,omitempty"`
	RightToLeft        *Font            `xml:"rtl,omitempty"`
	ExtLst             *innerXML        `xml:"extLst,omitempty"`
}

// SolidFill directly maps the solidFill element. The color that is not
// the srgb color (the scheme color, the hsl color or the system color of a
// loaded presentation, with the color modifiers) is preserved as-is in the
// Raw field (the raw content of the element) and is written as-is on save.
type SolidFill struct {
	SolidRGBColor *SolidRGBColor `xml:"srgbClr"`
	Raw           string         `xml:",innerxml"`
}

// SolidRGBColor defines the srgb color (a:srgbClr) element of the solid
// fill: the color in the sRGB color space, the val attribute is the hex
// value of the color (for example "00008b").
type SolidRGBColor struct {
	Val string `xml:"val,attr"`
}

// encodeHyperlink directly maps the hlinkClick or the hlinkMouseOver
// element, for the serialize on save.
type encodeHyperlink struct {
	ID      string `xml:"r:id,attr"`
	Action  string `xml:"action,attr,omitempty"`
	Tooltip string `xml:"tooltip,attr,omitempty"`
}

// Hyperlink directly maps the hlinkClick or hlinkMouseOver element of
// the run properties or of the common non-visual properties.
type Hyperlink struct {
	ID      string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
	Action  string `xml:"action,attr,omitempty"`
	Tooltip string `xml:"tooltip,attr,omitempty"`
}

// Font defines a font typeface element (a:latin, a:ea or a:cs) of the run
// properties.
type Font struct {
	Typeface string `xml:"typeface,attr"`
}
