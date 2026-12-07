// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import "fmt"

// GetConnectors provides a function to get the connectors (p:cxnSp) of the
// slide by the given slide id, in the document order of the shape tree. The
// connectors are returned by value: the edits of the returned slice do not
// affect the slide.
func (f *File) GetConnectors(slideID int) ([]Connector, error) {
	var connectors []Connector
	slide, err := f.slideReader(slideID)
	if err != nil {
		return connectors, err
	}

	for _, d := range slide.getConnectors() {
		connectors = append(connectors, toConnector(d))
	}

	return connectors, nil
}

// getConnectors returns the connectors of the slide, in the document order.
func (ds *decodeSlide) getConnectors() []decodeConnector {
	var connectors []decodeConnector
	for i := range ds.CommonSlideData.ShapeTree.Children {
		if child := ds.CommonSlideData.ShapeTree.Children[i].Connector; child != nil {
			connectors = append(connectors, *child)
		}
	}

	return connectors
}

// GetConnector provides a function to get a connector by given slide id and
// connector id (the id attribute of the p:cNvPr element). The connector is
// returned by value: the edits of the returned value do not affect the slide.
func (f *File) GetConnector(slideID int, connectorID int) (Connector, error) {
	connectors, err := f.GetConnectors(slideID)
	if err != nil {
		return Connector{}, err
	}

	for _, conn := range connectors {
		if conn.NonVisualConnectorProperties != nil &&
			conn.NonVisualConnectorProperties.CommonNonVisualProperties != nil &&
			conn.NonVisualConnectorProperties.CommonNonVisualProperties.ID == connectorID {
			return conn, nil
		}
	}

	return Connector{}, ErrConnectorNotExist{connectorID}
}

// ConnectorOptions defines the options of the new connector: the shapes the
// ends of the connector are attached to (the a:stCxn and the a:endCxn
// elements of the connector). The shape id of 0 (the default) leaves the end
// of the connector free. The connection site indices of the common shapes
// (the rect, the roundRect): 0 is the top, 1 is the left, 2 is the bottom,
// 3 is the right side of the shape.
type ConnectorOptions struct {
	// StartShapeID, EndShapeID are the ids of the shapes (the id attribute
	// of the p:cNvPr element) the start and the end of the connector are
	// attached to, 0 for the free end.
	StartShapeID int
	EndShapeID   int
	// StartConnectionSite, EndConnectionSite are the indices of the
	// connection sites of the attached shapes.
	StartConnectionSite int
	EndConnectionSite   int
}

// CreateConnector provides the function to create a new connector
// (p:cxnSp shape) by given slide id and returns the id of the connector in
// the slide after it was appended. The options attach the ends of the
// connector to the shapes of the slide (nil keeps both ends free): the
// attached connector follows the shapes in the editor, the free connector
// is a static line. The attached shapes must exist in the shape tree.
func (f *File) CreateConnector(slideID int, shapeProperties ShapeProperties, opts *ConnectorOptions) (int, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return -1, err
	}

	var o ConnectorOptions
	if opts != nil {
		o = *opts
	}

	// the attached shapes must exist in the shape tree, the same way
	// SetShapeHyperLink checks the shape id
	if o.StartShapeID != 0 {
		sp, pic, grp := findShapeInTree(slide.CommonSlideData.ShapeTree.Children, o.StartShapeID)
		if sp == nil && pic == nil && grp == nil {
			return -1, ErrShapeNotExist{o.StartShapeID}
		}
	}
	if o.EndShapeID != 0 {
		sp, pic, grp := findShapeInTree(slide.CommonSlideData.ShapeTree.Children, o.EndShapeID)
		if sp == nil && pic == nil && grp == nil {
			return -1, ErrShapeNotExist{o.EndShapeID}
		}
	}

	// the connector id must be unique in the whole shape tree (sp + pic +
	// cxnSp), the same way CreateShape and AddImage allocate shape ids
	connectorID := f.nextShapeID(slide)

	name := fmt.Sprintf("Connector %d", connectorID)
	newConnector := decodeConnector{
		NonVisualConnectorProperties: &decodeNonVisualConnectorProperties{
			CommonNonVisualProperties: &decodeCommonNonVisualProperties{
				ID:   connectorID,
				Name: name,
			},
			// the connector non-visual properties and the non-visual
			// properties elements are expected by the consumers (the same
			// way CreateShape writes the empty elements of the shape)
			CommonNonVisualConnectorProperties: &CommonNonVisualConnectorProperties{
				StCxn:  newConnection(o.StartShapeID, o.StartConnectionSite),
				EndCxn: newConnection(o.EndShapeID, o.EndConnectionSite),
			},
			NonVisualProperties: &decodeNonVisualProperties{},
		},
		ShapeProperties: &shapeProperties,
	}

	// the new connector is appended to the end of the shape tree: it is
	// drawn above the existing shapes of the slide
	slide.CommonSlideData.ShapeTree.Children = append(slide.CommonSlideData.ShapeTree.Children, decodeShapeTreeChild{Connector: &newConnector})

	return connectorID, nil
}

// newConnection returns the shape connection of the connector end, nil when
// the end is free (the shape id of 0).
func newConnection(shapeID, site int) *Connection {
	if shapeID == 0 {
		return nil
	}
	return &Connection{ID: shapeID, Idx: site}
}

// DeleteConnector provides a function to delete a connector on the slide by
// given slide id and connector id (the id attribute of the p:cNvPr element).
func (f *File) DeleteConnector(slideID int, connectorID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	children := slide.CommonSlideData.ShapeTree.Children

	deleteIndex := -1
	for i := range children {
		if conn := children[i].Connector; conn != nil &&
			conn.NonVisualConnectorProperties != nil &&
			conn.NonVisualConnectorProperties.CommonNonVisualProperties != nil &&
			conn.NonVisualConnectorProperties.CommonNonVisualProperties.ID == connectorID {

			deleteIndex = i

			break
		}
	}

	if deleteIndex == -1 {
		return ErrConnectorNotExist{connectorID}
	}

	slide.CommonSlideData.ShapeTree.Children = append(children[:deleteIndex], children[deleteIndex+1:]...)

	return nil
}
