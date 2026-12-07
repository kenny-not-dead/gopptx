// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"bytes"
	"strings"
)

// Shape defines a shape (p:sp element) of the slide shape tree: the
// non-visual properties of the shape (the id and the name of the shape, the
// hyperlink), the properties of the shape (the position, the size, the
// geometry, the fills and the line) and the text body of the shape.
//
// The shapes of the slide are returned by the GetShapes function in the
// document order of the shape tree (the z-order of the shapes). The shape is
// returned by value: the edits of the returned value do not affect the slide,
// the slide is modified by the Set* and the Create* functions of the library.
type Shape struct {
	NonVisualShapeProperties *NonVisualShapeProperties
	ShapeProperties          *ShapeProperties
	Style                    *innerXML
	TextBody                 *TextBody
}

// NonVisualShapeProperties defines the non-visual properties of the shape
// (p:nvSpPr element): the common non-visual properties (the id and the name
// of the shape, the hyperlink), the common non-visual shape properties (the
// text box flag and the shape locks) and the non-visual properties (the
// placeholder, the custom data list).
type NonVisualShapeProperties struct {
	CommonNonVisualProperties      *CommonNonVisualProperties
	CommonNonVisualShapeProperties *CommonNonVisualShapeProperties
	NonVisualProperties            *NonVisualProperties
}

// CommonNonVisualProperties defines the common non-visual properties
// (p:cNvPr element) of the shape, of the picture, of the connector or of the
// graphic frame: the id of the shape (the id attribute, the unique id of the
// shape in the shape tree of the slide), the name of the shape (the name
// attribute) and the hyperlink of the shape (the a:hlinkClick and the
// a:hlinkMouseOver elements, the link is resolved by the relationship id in
// the slide rels part).
type CommonNonVisualProperties struct {
	ID                 int
	Name               string
	Descrip            string
	Hidden             *int
	Title              string
	HyperlinkClick     *Hyperlink
	HyperlinkMouseOver *Hyperlink
	ExtLst             *ExtLst
}

// CommonNonVisualShapeProperties defines the common non-visual shape
// properties (p:cNvSpPr element) of the shape: the text box flag (the txBox
// attribute, the shape is a text box when the attribute is 1) and the shape
// locks (the a:spLocks element, for example the noGrp attribute that keeps
// the shape from being grouped).
type CommonNonVisualShapeProperties struct {
	TxBox      *XMLBool
	ShapeLocks *ShapeLocks
}

// NonVisualProperties defines the non-visual properties (p:nvPr element) of
// the shape: the placeholder (the p:ph element, the type of the placeholder
// and the index of the placeholder of the layout), the custom data list (the
// p:custDataLst element, the media reference of the shape, preserved as-is)
// and the extension list (the p:extLst element, preserved as-is).
type NonVisualProperties struct {
	Ph          *Ph
	CustDataLst *innerXML
	ExtLst      *innerXML
}

// Picture defines a picture (p:pic element) of the slide shape tree: the
// non-visual properties of the picture (the id and the name of the picture),
// the blip fill of the picture (the reference of the image part by the
// relationship id, the crop of the image and the fill rectangle) and the
// properties of the picture (the position, the size and the line).
//
// The pictures of the slide are returned by the GetPictures function in the
// document order of the shape tree. The data of the image is not a part of
// the picture, it is the media part of the package referenced by the embed
// attribute of the blip, get the data by the GetImage function.
type Picture struct {
	NonVisualPictureProperties *NonVisualPictureProperties
	BlipFill                   *BlipFill
	ShapeProperties            *ShapeProperties
}

// NonVisualPictureProperties defines the non-visual properties of the
// picture (p:nvPicPr element): the common non-visual properties (the id and
// the name of the picture), the common non-visual picture properties (the
// prefer relative resize flag and the picture locks, for example the
// noChangeAspect attribute that keeps the aspect ratio of the image) and the
// non-visual properties (the placeholder of the picture).
type NonVisualPictureProperties struct {
	CommonNonVisualProperties        *CommonNonVisualProperties
	CommonNonVisualPictureProperties *CommonNonVisualPictureProperties
	NonVisualProperties              *NonVisualProperties
}

// CommonNonVisualPictureProperties defines the common non-visual picture
// properties (p:cNvPicPr element) of the picture: the prefer relative resize
// flag (the preferRelativeResize attribute) and the picture locks (the
// a:picLocks element, the noChangeAspect attribute keeps the aspect ratio of
// the image).
type CommonNonVisualPictureProperties struct {
	PreferRelativeResize *int
	PicLocks             *PicLocks
}

// Connector defines a connector (p:cxnSp element) of the slide shape tree:
// the non-visual properties of the connector (the id and the name of the
// connector) and the properties of the connector (the position, the size,
// the geometry and the line, the same way the shape uses them).
//
// The connectors of the slide are the lines that link the shapes of the
// slide, they are returned by the GetConnectors function in the document
// order of the shape tree.
type Connector struct {
	NonVisualConnectorProperties *NonVisualConnectorProperties
	ShapeProperties              *ShapeProperties
}

// NonVisualConnectorProperties defines the non-visual properties of the
// connector (p:nvCxnSpPr element): the common non-visual properties (the id
// and the name of the connector), the common non-visual connector properties
// (the cNvCxnSpPr element) and the non-visual properties (the placeholder of
// the connector).
type NonVisualConnectorProperties struct {
	CommonNonVisualProperties          *CommonNonVisualProperties
	CommonNonVisualConnectorProperties *CommonNonVisualConnectorProperties
	NonVisualProperties                *NonVisualProperties
}

// GroupShape defines a group shape (p:grpSp element) of the slide shape
// tree: the non-visual properties of the group, the properties of the group
// (the transform of the group) and the children of the group (the shapes,
// the pictures, the connectors, the graphic frames and the nested groups,
// the groups can be nested).
//
// The groups of the slide are returned by the GetGroups function in the
// document order of the shape tree.
type GroupShape struct {
	NonVisualGroupShapeProperties *NonVisualGroupShapeProperties
	GroupShapeProperties          *GroupShapeProperties
	Shape                         []Shape
	Picture                       []Picture
	Connector                     []Connector
	GraphicFrame                  []GraphicFrame
	GroupShape                    []GroupShape
}

// NonVisualGroupShapeProperties defines the non-visual properties of the
// group shape (p:nvGrpSpPr element): the common non-visual properties (the
// id and the name of the group), the common non-visual group shape
// properties (the cNvGrpSpPr element) and the non-visual properties (the
// placeholder of the group).
type NonVisualGroupShapeProperties struct {
	CommonNonVisualProperties           *CommonNonVisualProperties
	CommonNonVisualGroupShapeProperties *CommonNonVisualGroupShapeProperties
	NonVisualProperties                 *NonVisualProperties
}

// GroupShapeProperties defines the properties of the group shape (p:grpSpPr
// element) and of the shape tree of the slide: the transform of the group
// (the offset and the extents of the group, the offset and the extents of
// the children of the group).
//
// The properties of the shape tree of the slide are returned by the
// GetGroupShapeProperties function.
type GroupShapeProperties struct {
	Xfrm *Xfrm
}

// GraphicFrame defines a graphic frame (p:graphicFrame element) of the slide
// shape tree: the graphic frame that contains the table (the a:tbl element)
// or the chart (the reference of the chart part by the relationship id).
//
// The graphic frames of the table are returned by the GetTables function and
// the graphic frames of the chart by the GetCharts function, both in the
// document order of the shape tree.
type GraphicFrame struct {
	NonVisualGraphicFrameProperties *NonVisualGraphicFrameProperties
	Xfrm                            *Xfrm
	Graphic                         *Graphic
}

// NonVisualGraphicFrameProperties defines the non-visual properties of the
// graphic frame (p:nvGraphicFramePr element): the common non-visual
// properties (the id and the name of the graphic frame), the common
// non-visual graphic frame properties (the p:cNvGraphicFramePr element, the
// locks of the graphic frame, preserved as-is) and the non-visual properties
// (the p:nvPr element, preserved as-is).
type NonVisualGraphicFrameProperties struct {
	CommonNonVisualProperties             *CommonNonVisualProperties
	CommonNonVisualGraphicFrameProperties *innerXML
	NonVisualProperties                   *innerXML
}

// Graphic defines the graphic element (a:graphic) of the graphic frame: the
// graphic data of the graphic frame (the table or the chart reference).
type Graphic struct {
	GraphicData *GraphicData
}

// GraphicData defines the graphic data element (a:graphicData) of the
// graphic frame: the uri of the graphic (the uri attribute, the
// "http://schemas.openxmlformats.org/drawingml/2006/table" uri for the
// table and the
// "http://schemas.openxmlformats.org/drawingml/2006/chart" uri for the
// chart), the table data (when the graphic frame contains the table) or the
// chart reference (when the graphic frame contains the chart). The raw
// content of the graphic data that is not modeled (for example the chart
// reference of a loaded presentation) is preserved as-is on the round trip.
type GraphicData struct {
	URI       string
	TableData *TableData
	ChartRef  *ChartRef
	// RawContent is the raw content of the graphic data element; it is
	// empty for the graphic frames created by the AddTable and the AddChart
	// functions.
	RawContent string
	// TableModified is set when the table is modified by the public API
	// (the SetTableCell and the SetTableCellText functions): the table is
	// then serialized from the model on save instead of the raw content.
	TableModified bool
}

// The shape tree helpers below operate on the common slide data (the p:cSld
// element, the CT_CommonSlideData of the ECMA-376 schema): the background and
// the shape tree that a slide, a slide layout and a slide master part all
// share. Because the three parts embed the same decodeSlideData, the
// shape-tree operations (find a shape by its id, list the shapes, delete a
// shape, the next free id) are the same for all of them, so they are defined
// once here, on the decodeSlideData type.

// findShape provides a function to find the shape by the given id in the shape
// tree of the common slide data (the slide, the slide layout or the slide
// master part). It returns nil when the shape is not found.
func (cs *decodeSlideData) findShape(shapeID int) *decodeShape {
	for i := range cs.ShapeTree.Children {
		child := &cs.ShapeTree.Children[i]
		if child.Shape == nil {
			continue
		}
		nv := child.Shape.NonVisualShapeProperties
		if nv == nil || nv.CommonNonVisualProperties == nil {
			continue
		}
		if nv.CommonNonVisualProperties.ID == shapeID {
			return child.Shape
		}
	}

	return nil
}

// findTreeChild provides a function to find the child of the shape tree by
// the given id, recursing into the group shapes (the children of the groups
// are matched, the group shape itself is matched by its own id). It returns
// the found child (one of the fields is non-nil) or nil when the child is
// not found.
func findTreeChild(children []decodeShapeTreeChild, shapeID int) *decodeShapeTreeChild {
	for i := range children {
		child := &children[i]
		switch {
		case child.Shape != nil:
			nv := child.Shape.NonVisualShapeProperties
			if nv != nil && nv.CommonNonVisualProperties != nil && nv.CommonNonVisualProperties.ID == shapeID {
				return child
			}
		case child.Picture != nil:
			nv := child.Picture.NonVisualPictureProperties
			if nv != nil && nv.CommonNonVisualProperties != nil && nv.CommonNonVisualProperties.ID == shapeID {
				return child
			}
		case child.Connector != nil:
			nv := child.Connector.NonVisualConnectorProperties
			if nv != nil && nv.CommonNonVisualProperties != nil && nv.CommonNonVisualProperties.ID == shapeID {
				return child
			}
		case child.GraphicFrame != nil:
			nv := child.GraphicFrame.NonVisualGraphicFrameProperties
			if nv != nil && nv.CommonNonVisualProperties != nil && nv.CommonNonVisualProperties.ID == shapeID {
				return child
			}
		case child.GroupShape != nil:
			nv := child.GroupShape.NonVisualGroupShapeProperties
			if nv != nil && nv.CommonNonVisualProperties != nil && nv.CommonNonVisualProperties.ID == shapeID {
				return child
			}
			if found := findTreeChild(child.GroupShape.Children, shapeID); found != nil {
				return found
			}
		}
	}

	return nil
}

// findTreeShape provides a function to find the shape (the p:sp element) by
// the given id in the shape tree, recursing into the group shapes (the text
// functions match the shapes of the groups too). It returns nil when the
// shape is not found.
func findTreeShape(children []decodeShapeTreeChild, shapeID int) *decodeShape {
	child := findTreeChild(children, shapeID)
	if child == nil {
		return nil
	}

	return child.Shape
}

// findShapePropertiesInTree provides a function to find the shape properties
// (the p:spPr element) of the child of the shape tree by the given id: the
// shapes, the pictures and the connectors have the shape properties, the
// children of the group shapes are matched too (the group shape itself has
// the group shape properties instead, the graphic frame has no fill or
// line). It returns the pointer to the field of the shape properties (the
// caller allocates the element by assigning to it when needed) and false
// when no child with the shape properties is found.
func findShapePropertiesInTree(children []decodeShapeTreeChild, shapeID int) (**ShapeProperties, bool) {
	child := findTreeChild(children, shapeID)
	if child == nil {
		return nil, false
	}
	switch {
	case child.Shape != nil:
		return &child.Shape.ShapeProperties, true
	case child.Picture != nil:
		return &child.Picture.ShapeProperties, true
	case child.Connector != nil:
		return &child.Connector.ShapeProperties, true
	}

	return nil, false
}

// findXfrmInTree provides a function to find the xfrm element of the child
// of the shape tree by the given id, recursing into the group shapes: the
// shapes, the pictures and the connectors keep it in the shape properties,
// the graphic frames and the group shapes keep it in their own elements.
// It returns the pointer to the field of the xfrm and false when no such
// child is found.
func findXfrmInTree(children []decodeShapeTreeChild, shapeID int) (**Xfrm, bool) {
	child := findTreeChild(children, shapeID)
	if child == nil {
		return nil, false
	}
	switch {
	case child.GraphicFrame != nil:
		return &child.GraphicFrame.Xfrm, true
	case child.GroupShape != nil:
		if child.GroupShape.GroupShapeProperties == nil {
			child.GroupShape.GroupShapeProperties = &decodeGroupShapeProperties{}
		}
		return &child.GroupShape.GroupShapeProperties.Xfrm, true
	case child.Shape != nil:
		if child.Shape.ShapeProperties == nil {
			child.Shape.ShapeProperties = &ShapeProperties{}
		}
		return &child.Shape.ShapeProperties.Xfrm, true
	case child.Picture != nil:
		if child.Picture.ShapeProperties == nil {
			child.Picture.ShapeProperties = &ShapeProperties{}
		}
		return &child.Picture.ShapeProperties.Xfrm, true
	case child.Connector != nil:
		if child.Connector.ShapeProperties == nil {
			child.Connector.ShapeProperties = &ShapeProperties{}
		}
		return &child.Connector.ShapeProperties.Xfrm, true
	}

	return nil, false
}

// shapes returns the shapes of the common slide data, in the document order.
func (cs *decodeSlideData) shapes() []decodeShape {
	var shapes []decodeShape
	for i := range cs.ShapeTree.Children {
		if child := cs.ShapeTree.Children[i].Shape; child != nil {
			shapes = append(shapes, *child)
		}
	}

	return shapes
}

// deleteShape provides a function to delete the shape by the given id from the
// shape tree of the common slide data. It returns false when the shape is not
// found.
func (cs *decodeSlideData) deleteShape(shapeID int) bool {
	for i := range cs.ShapeTree.Children {
		child := &cs.ShapeTree.Children[i]
		if child.Shape == nil {
			continue
		}
		nv := child.Shape.NonVisualShapeProperties
		if nv == nil || nv.CommonNonVisualProperties == nil {
			continue
		}
		if nv.CommonNonVisualProperties.ID == shapeID {
			children := cs.ShapeTree.Children
			cs.ShapeTree.Children = append(children[:i], children[i+1:]...)
			return true
		}
	}

	return false
}

// nextShapeID provides a function to get the next free id of the shape of the
// shape tree of the common slide data: the max id of the children of the shape
// tree (the shapes, the pictures, the connectors and the groups, the shapes
// of the groups are searched recursively, the ids must be unique in the whole
// shape tree) plus one.
func (cs *decodeSlideData) nextShapeID() int {
	return nextShapeIDInTree(cs.ShapeTree.Children) + 1
}

// nextShapeIDInTree provides a function to get the max id of the children of
// the shape tree, searching the group shapes recursively.
func nextShapeIDInTree(children []decodeShapeTreeChild) int {
	maxID := 0
	for i := range children {
		child := &children[i]
		var id int
		switch {
		case child.Shape != nil &&
			child.Shape.NonVisualShapeProperties != nil &&
			child.Shape.NonVisualShapeProperties.CommonNonVisualProperties != nil:
			id = child.Shape.NonVisualShapeProperties.CommonNonVisualProperties.ID
		case child.Picture != nil &&
			child.Picture.NonVisualPictureProperties != nil &&
			child.Picture.NonVisualPictureProperties.CommonNonVisualProperties != nil:
			id = child.Picture.NonVisualPictureProperties.CommonNonVisualProperties.ID
		case child.Connector != nil &&
			child.Connector.NonVisualConnectorProperties != nil &&
			child.Connector.NonVisualConnectorProperties.CommonNonVisualProperties != nil:
			id = child.Connector.NonVisualConnectorProperties.CommonNonVisualProperties.ID
		case child.GroupShape != nil:
			if child.GroupShape.NonVisualGroupShapeProperties != nil &&
				child.GroupShape.NonVisualGroupShapeProperties.CommonNonVisualProperties != nil {
				id = child.GroupShape.NonVisualGroupShapeProperties.CommonNonVisualProperties.ID
			}
			if inner := nextShapeIDInTree(child.GroupShape.Children); inner > id {
				id = inner
			}
		}
		if id > maxID {
			maxID = id
		}
	}

	return maxID
}

// shapeTreeOrder returns the order (the z-order) of the children of the
// shape tree of the common slide data, in the document order. The children
// without the common non-visual properties (the cNvPr element is absent in
// the part) are not identified by the id and are not in the returned order.
func (cs *decodeSlideData) shapeTreeOrder() []ShapeOrder {
	var shapeOrder []ShapeOrder
	for i := range cs.ShapeTree.Children {
		if entry, ok := shapeOrderOf(&cs.ShapeTree.Children[i]); ok {
			shapeOrder = append(shapeOrder, entry)
		}
	}

	return shapeOrder
}

// reorderShapeTree reorders the children of the shape tree of the common
// slide data by the given order: the given order must contain every child
// of the shape tree exactly once. The given order is checked as the
// permutation of the children (the multiset equality: the shape ids of the
// shape tree can be duplicated, the same as the ids of the placeholders of
// the slide layout of the template), the duplicated entries are matched to
// the children in the document order.
func (cs *decodeSlideData) reorderShapeTree(shapeOrder []ShapeOrder) error {
	children := cs.ShapeTree.Children

	entries := make([]ShapeOrder, len(children))
	for i := range children {
		entry, ok := shapeOrderOf(&children[i])
		if !ok {
			// the child has no id (the cNvPr element is absent in the part
			// XML): it can not be identified in the given order
			return ErrShapeOrderInvalid
		}
		entries[i] = entry
	}
	if len(shapeOrder) != len(entries) {
		return ErrShapeOrderInvalid
	}

	used := make([]bool, len(children))
	reordered := make([]decodeShapeTreeChild, 0, len(shapeOrder))
	for _, entry := range shapeOrder {
		matched := -1
		for i := range entries {
			if used[i] || entries[i] != entry {
				continue
			}
			matched = i
			break
		}
		if matched == -1 {
			return ErrShapeOrderInvalid
		}
		used[matched] = true
		reordered = append(reordered, children[matched])
	}

	cs.ShapeTree.Children = reordered

	return nil
}

// moveShapeOrderEntry returns the shape order with the source entry moved
// before the target entry (the duplicated ids are matched in the document
// order).
func moveShapeOrderEntry(shapeOrder []ShapeOrder, sourceID, targetID int) ([]ShapeOrder, error) {
	sourceIdx, targetIdx := -1, -1
	for i, entry := range shapeOrder {
		if entry.ID == sourceID {
			sourceIdx = i
		}
		if entry.ID == targetID {
			targetIdx = i
		}
	}
	if sourceIdx == -1 {
		return nil, ErrShapeNotExist{sourceID}
	}
	if targetIdx == -1 {
		return nil, ErrShapeNotExist{targetID}
	}
	if sourceIdx == targetIdx {
		return shapeOrder, nil
	}

	moved := shapeOrder[sourceIdx]
	shapeOrder = append(shapeOrder[:sourceIdx], shapeOrder[sourceIdx+1:]...)
	if targetIdx > sourceIdx {
		targetIdx--
	}
	return append(shapeOrder[:targetIdx], append([]ShapeOrder{moved}, shapeOrder[targetIdx:]...)...), nil
}

// commonSlideDataUnsupportedElement checks the raw bytes of the common slide
// data of the layout or the master part for the elements that the round trip
// does not model, and returns the name of the found element ("" when none).
func commonSlideDataUnsupportedElement(raw []byte) string {
	for _, element := range []string{
		":grpSp>", ":overrideClrMapping",
	} {
		if bytes.Contains(raw, []byte(element)) {
			return strings.TrimPrefix(element, ":")
		}
	}
	// the markup compatibility element of the common slide data is not
	// modeled by the layout and the master round trip
	if i := bytes.Index(raw, []byte("<p:cSld")); i != -1 {
		if j := bytes.Index(raw, []byte("</p:cSld>")); j > i {
			if bytes.Contains(raw[i:j], []byte("<mc:AlternateContent")) {
				return "the markup compatibility element of the common slide data"
			}
		}
	}
	return ""
}
