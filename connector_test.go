// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"fmt"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// TestGetConnectors checks the get of the connectors of the slide by the
// slide id: the slide without the connectors returns the empty list, the
// created connectors are returned in the document order, the slide that is
// not in the presentation returns the error.
func TestGetConnectors(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	// the slide without the connectors
	connectors, err := f.GetConnectors(257)
	assert.NoError(t, err)
	assert.Empty(t, connectors)

	// the slide that is not in the presentation
	_, err = f.GetConnectors(999)
	assert.EqualError(t, err, ErrSlideNotExist{SlideID: 999}.Error())
}

// TestGetConnector checks the get of the connector by the slide id and the
// connector id: the created connector is returned with the name and the
// properties, the connector that is not in the slide returns the error.
func TestGetConnector(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	// the connector that is not in the slide
	_, err = f.GetConnector(257, 999)
	assert.EqualError(t, err, ErrConnectorNotExist{ConnectorID: 999}.Error())

	shapeProperties := ShapeProperties{
		Xfrm: &Xfrm{
			Offset:  &Offset{X: 1000000, Y: 1000000},
			Extents: &Extents{CX: 3000000, CY: 0},
		},
	}
	connectorID, err := f.CreateConnector(257, shapeProperties, nil)
	assert.NoError(t, err)

	connector, err := f.GetConnector(257, connectorID)
	assert.NoError(t, err)
	assert.Equal(t, connectorID, connector.NonVisualConnectorProperties.CommonNonVisualProperties.ID)
	assert.Equal(t, "Connector "+strconv.Itoa(connectorID), connector.NonVisualConnectorProperties.CommonNonVisualProperties.Name)
	assert.Equal(t, 1000000, connector.ShapeProperties.Xfrm.Offset.X)
	assert.Equal(t, 3000000, connector.ShapeProperties.Xfrm.Extents.CX)

	// the slide that is not in the presentation
	_, err = f.GetConnector(999, connectorID)
	assert.EqualError(t, err, ErrSlideNotExist{SlideID: 999}.Error())
}

// TestCreateConnector checks the create of the connector by the slide id:
// the id of the created connector is unique in the whole shape tree of the
// slide (the shapes, the pictures, the connectors and the groups), the
// created connectors are kept in the document order and the connector is
// preserved on the round trip.
func TestCreateConnector(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	// the slide that is not in the presentation
	_, err = f.CreateConnector(999, ShapeProperties{}, nil)
	assert.EqualError(t, err, ErrSlideNotExist{SlideID: 999}.Error())

	// the ids of the created connectors are the max id of the shape tree of
	// the slide plus one
	firstID, err := f.CreateConnector(257, ShapeProperties{}, nil)
	assert.NoError(t, err)
	secondID, err := f.CreateConnector(257, ShapeProperties{}, nil)
	assert.NoError(t, err)
	assert.Equal(t, firstID+1, secondID)

	// the connectors are returned in the document order
	connectors, err := f.GetConnectors(257)
	assert.NoError(t, err)
	assert.Len(t, connectors, 2)
	assert.Equal(t, firstID, connectors[0].NonVisualConnectorProperties.CommonNonVisualProperties.ID)
	assert.Equal(t, secondID, connectors[1].NonVisualConnectorProperties.CommonNonVisualProperties.ID)

	// the connector is preserved on the round trip
	out := filepath.Join(t.TempDir(), "connectors.pptx")
	assert.NoError(t, f.SaveAs(out))
	assert.Equal(t, 2, strings.Count(string(readZipPart(t, out, "ppt/slides/slide2.xml")), "<p:cxnSp>"))

	reopened, err := OpenFile(out)
	assert.NoError(t, err)
	defer reopened.Close()
	_, err = reopened.GetConnector(257, firstID)
	assert.NoError(t, err)
	_, err = reopened.GetConnector(257, secondID)
	assert.NoError(t, err)
}

// TestCreateConnectorOptions checks the connector options: the ends of the
// connector are attached to the shapes of the slide (the a:stCxn and the
// a:endCxn elements of the cNvCxnSpPr), the attached shapes must exist and
// the free ends have no connection elements.
func TestCreateConnectorOptions(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	// the attached shapes must exist in the shape tree
	_, err = f.CreateConnector(257, ShapeProperties{}, &ConnectorOptions{
		StartShapeID: 999,
	})
	assert.EqualError(t, err, ErrShapeNotExist{ShapeID: 999}.Error())
	_, err = f.CreateConnector(257, ShapeProperties{}, &ConnectorOptions{
		EndShapeID: 999,
	})
	assert.EqualError(t, err, ErrShapeNotExist{ShapeID: 999}.Error())

	// the slide that is not in the presentation
	_, err = f.CreateConnector(999, ShapeProperties{}, &ConnectorOptions{})
	assert.EqualError(t, err, ErrSlideNotExist{SlideID: 999}.Error())

	// the shapes of the slide 2 of the fixture, the connector is attached
	// to the right side of the first shape and the left side of the second
	// one (the connection sites 3 and 1)
	shapes, err := f.GetShapes(257)
	assert.NoError(t, err)
	assert.GreaterOrEqual(t, len(shapes), 2)
	firstID := shapes[0].NonVisualShapeProperties.CommonNonVisualProperties.ID
	secondID := shapes[1].NonVisualShapeProperties.CommonNonVisualProperties.ID

	connectorID, err := f.CreateConnector(257, ShapeProperties{}, &ConnectorOptions{
		StartShapeID:        firstID,
		StartConnectionSite: 3,
		EndShapeID:          secondID,
		EndConnectionSite:   1,
	})
	assert.NoError(t, err)

	// the connection elements are written to the connector
	out := filepath.Join(t.TempDir(), "connector-bindings.pptx")
	assert.NoError(t, f.SaveAs(out))
	slideXML := string(readZipPart(t, out, "ppt/slides/slide2.xml"))
	assert.Contains(t, slideXML,
		fmt.Sprintf(`<a:stCxn id="%d" idx="3"/>`, firstID))
	assert.Contains(t, slideXML,
		fmt.Sprintf(`<a:endCxn id="%d" idx="1"/>`, secondID))

	// the connector is read back with the attached shapes
	reopened, err := OpenFile(out)
	assert.NoError(t, err)
	defer reopened.Close()
	connector, err := reopened.GetConnector(257, connectorID)
	assert.NoError(t, err)
	cxnProps := connector.NonVisualConnectorProperties.CommonNonVisualConnectorProperties
	if cxnProps == nil || cxnProps.StCxn == nil || cxnProps.EndCxn == nil ||
		cxnProps.StCxn.ID != firstID || cxnProps.StCxn.Idx != 3 ||
		cxnProps.EndCxn.ID != secondID || cxnProps.EndCxn.Idx != 1 {
		t.Fatalf("the attached shapes are not read back: %+v", cxnProps)
	}

	// the free ends have no connection elements
	f2 := NewFile()
	defer f2.Close()
	_, err = f2.CreateConnector(f2.GetSlideList()[0], ShapeProperties{}, nil)
	assert.NoError(t, err)
	outFree := filepath.Join(t.TempDir(), "connector-free.pptx")
	assert.NoError(t, f2.SaveAs(outFree))
	freeXML := string(readZipPart(t, outFree, "ppt/slides/slide1.xml"))
	assert.NotContains(t, freeXML, "stCxn")
	assert.NotContains(t, freeXML, "endCxn")
}

// TestSetShapePropertiesOnConnector checks that the shape property
// functions (SetShapeLine, GetShapeLine, DeleteShapeLine, SetShapeFill,
// GetShapeFill, SetShapeXfrm) and the hyperlink functions work with the
// connectors: the connector that is created by CreateConnector is matched
// by its id, the properties are written to the connector shape properties
// and are preserved on the round trip.
func TestSetShapePropertiesOnConnector(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	connectorID, err := f.CreateConnector(257, ShapeProperties{}, nil)
	assert.NoError(t, err)

	// the line of the connector is set, read and deleted
	width := 19050
	err = f.SetShapeLine(257, connectorID, Line{
		Width:     &width,
		SolidFill: &SolidFill{SolidRGBColor: &SolidRGBColor{Val: "404040"}},
		TailEnd:   &LineEnd{Type: "triangle"},
	})
	assert.NoError(t, err)

	line, err := f.GetShapeLine(257, connectorID)
	assert.NoError(t, err)
	if line == nil || line.Width == nil || *line.Width != width ||
		line.SolidFill == nil || line.SolidFill.SolidRGBColor == nil ||
		line.SolidFill.SolidRGBColor.Val != "404040" {
		t.Fatalf("the line of the connector is not read back: %+v", line)
	}

	assert.NoError(t, f.DeleteShapeLine(257, connectorID))
	line, err = f.GetShapeLine(257, connectorID)
	assert.NoError(t, err)
	assert.Nil(t, line)

	// the line is set again for the round trip check
	err = f.SetShapeLine(257, connectorID, Line{
		Width:     &width,
		SolidFill: &SolidFill{SolidRGBColor: &SolidRGBColor{Val: "404040"}},
		TailEnd:   &LineEnd{Type: "triangle"},
	})
	assert.NoError(t, err)

	// the fill and the position of the connector
	fill := SolidFill{SolidRGBColor: &SolidRGBColor{Val: "2E75B6"}}
	assert.NoError(t, f.SetShapeFill(257, connectorID, fill))
	gotFill, err := f.GetShapeFill(257, connectorID)
	assert.NoError(t, err)
	if gotFill == nil || gotFill.SolidRGBColor == nil || gotFill.SolidRGBColor.Val != "2E75B6" {
		t.Fatalf("the fill of the connector is not read back: %+v", gotFill)
	}

	xfrm := Xfrm{
		Offset:  &Offset{X: 1000000, Y: 1000000},
		Extents: &Extents{CX: 3000000, CY: 0},
	}
	assert.NoError(t, f.SetShapeXfrm(257, connectorID, xfrm))

	// the hyperlink of the connector
	assert.NoError(t, f.SetShapeHyperLink(257, connectorID,
		"https://github.com/kenny-not-dead/gopptx", LinkTypeExternal))

	// the properties are preserved on the round trip
	out := filepath.Join(t.TempDir(), "connector-props.pptx")
	assert.NoError(t, f.SaveAs(out))

	reopened, err := OpenFile(out)
	assert.NoError(t, err)
	defer reopened.Close()

	connector, err := reopened.GetConnector(257, connectorID)
	assert.NoError(t, err)
	if connector.ShapeProperties == nil ||
		connector.ShapeProperties.Ln == nil ||
		connector.ShapeProperties.Ln.TailEnd == nil ||
		connector.ShapeProperties.Ln.TailEnd.Type != "triangle" {
		t.Fatalf("the line of the connector is not preserved: %+v", connector.ShapeProperties)
	}
	if connector.ShapeProperties.SolidFill == nil ||
		connector.ShapeProperties.SolidFill.SolidRGBColor == nil ||
		connector.ShapeProperties.SolidFill.SolidRGBColor.Val != "2E75B6" {
		t.Fatalf("the fill of the connector is not preserved: %+v", connector.ShapeProperties)
	}
	if connector.ShapeProperties.Xfrm == nil ||
		connector.ShapeProperties.Xfrm.Offset == nil ||
		connector.ShapeProperties.Xfrm.Offset.X != 1000000 {
		t.Fatalf("the xfrm of the connector is not preserved: %+v", connector.ShapeProperties)
	}

	ok, target, err := reopened.GetShapeHyperLink(257, connectorID)
	assert.NoError(t, err)
	assert.True(t, ok)
	assert.Equal(t, "https://github.com/kenny-not-dead/gopptx", target)
}

// TestSetShapePropertiesOnGroups checks that the shape functions match the
// children of the group shapes (the nested groups included): the text of
// the shape of the group, the fill and the xfrm of the shapes of the group.
func TestSetShapePropertiesOnGroups(t *testing.T) {
	f, err := OpenFile(groupFixture(t))
	assert.NoError(t, err)
	defer f.Close()

	// the text of the shape inside the nested group (the id 104)
	text, err := f.GetShapeText(257, 104)
	assert.NoError(t, err)
	assert.Equal(t, "inside nested group", text)

	assert.NoError(t, f.SetShapeText(257, 104, "replaced"))
	text, err = f.GetShapeText(257, 104)
	assert.NoError(t, err)
	assert.Equal(t, "replaced", text)

	// the fill of the shape inside the top level group (the id 102)
	assert.NoError(t, f.SetShapeFill(257, 102,
		SolidFill{SolidRGBColor: &SolidRGBColor{Val: "70AD47"}}))
	fill, err := f.GetShapeFill(257, 102)
	assert.NoError(t, err)
	if fill == nil || fill.SolidRGBColor == nil || fill.SolidRGBColor.Val != "70AD47" {
		t.Fatalf("the fill of the shape of the group is not read back: %+v", fill)
	}

	// the xfrm of the shape inside the group (the id 101)
	xfrm := Xfrm{
		Offset:  &Offset{X: 600000, Y: 600000},
		Extents: &Extents{CX: 1400000, CY: 500000},
	}
	assert.NoError(t, f.SetShapeXfrm(257, 101, xfrm))

	// the group shape itself is matched by SetShapeXfrm (the xfrm of the
	// group shape properties)
	groupXfrm := Xfrm{
		Offset:  &Offset{X: 300000, Y: 300000},
		Extents: &Extents{CX: 4000000, CY: 3000000},
	}
	assert.NoError(t, f.SetShapeXfrm(257, 100, groupXfrm))

	// the properties are preserved on the round trip
	out := filepath.Join(t.TempDir(), "group-props.pptx")
	assert.NoError(t, f.SaveAs(out))

	reopened, err := OpenFile(out)
	assert.NoError(t, err)
	defer reopened.Close()

	text, err = reopened.GetShapeText(257, 104)
	assert.NoError(t, err)
	assert.Equal(t, "replaced", text)

	fill, err = reopened.GetShapeFill(257, 102)
	assert.NoError(t, err)
	if fill == nil || fill.SolidRGBColor == nil || fill.SolidRGBColor.Val != "70AD47" {
		t.Fatalf("the fill of the shape of the group is not preserved: %+v", fill)
	}

	// the xfrm of the shape of the group and of the group itself are
	// written to the slide XML
	slideXML := string(readZipPart(t, out, "ppt/slides/slide2.xml"))
	assert.Contains(t, slideXML, `<a:off x="600000" y="600000"/>`)
	assert.Contains(t, slideXML, `<a:ext cx="1400000" cy="500000"/>`)
}

// TestDeleteConnector checks the delete of the connector by the slide id and
// the connector id: the connector that is not in the slide returns the
// error, the delete of the created connectors keeps the slide unchanged on
// the round trip.
func TestDeleteConnector(t *testing.T) {
	f, err := OpenFile(testFixture)
	assert.NoError(t, err)
	defer f.Close()

	// the connector that is not in the slide
	err = f.DeleteConnector(257, 999)
	assert.EqualError(t, err, ErrConnectorNotExist{ConnectorID: 999}.Error())

	// the slide that is not in the presentation
	err = f.DeleteConnector(999, 999)
	assert.EqualError(t, err, ErrSlideNotExist{SlideID: 999}.Error())

	// the delete of the created connector keeps the slide without the
	// connector
	connectorID, err := f.CreateConnector(257, ShapeProperties{}, nil)
	assert.NoError(t, err)
	err = f.DeleteConnector(257, connectorID)
	assert.NoError(t, err)

	// the connector is deleted
	_, err = f.GetConnector(257, connectorID)
	assert.EqualError(t, err, ErrConnectorNotExist{ConnectorID: connectorID}.Error())

	// the add and the delete of the connector keep the slide unchanged on
	// the round trip
	out := filepath.Join(t.TempDir(), "connectors.pptx")
	assert.NoError(t, f.SaveAs(out))
	assert.NoError(t, assertPartsEqual(t, testFixture, out))
}
