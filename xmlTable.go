// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"encoding/xml"
	"regexp"
)

// graphicDataURITable defines the value of the uri attribute of the
// a:graphicData element that contains a table (a:tbl).
const graphicDataURITable = "http://schemas.openxmlformats.org/drawingml/2006/table"

// graphicDataURIChart defines the value of the uri attribute of the
// a:graphicData element that contains the chart reference (c:chart).
const graphicDataURIChart = "http://schemas.openxmlformats.org/drawingml/2006/chart"

// decodeGraphicFrame directly maps the graphicFrame element of the shape
// tree (the table or the chart container).
type decodeGraphicFrame struct {
	NonVisualGraphicFrameProperties *decodeNonVisualGraphicFrameProperties `xml:"nvGraphicFramePr"`
	Xfrm                            *Xfrm                                  `xml:"xfrm"`
	Graphic                         *decodeGraphic                         `xml:"graphic"`
}

// decodeNonVisualGraphicFrameProperties directly maps the nvGraphicFramePr
// element of the graphic frame.
type decodeNonVisualGraphicFrameProperties struct {
	CommonNonVisualProperties             *decodeCommonNonVisualProperties `xml:"cNvPr"`
	CommonNonVisualGraphicFrameProperties *innerXML                        `xml:"cNvGraphicFramePr,omitempty"`
	NonVisualProperties                   *innerXML                        `xml:"nvPr,omitempty"`
}

type decodeGraphic struct {
	GraphicData *decodeGraphicData `xml:"graphicData"`
}

// decodeGraphicData directly maps the graphicData element of the graphic:
// the raw content that is not modeled is preserved on the round trip.
type decodeGraphicData struct {
	URI   string `xml:"uri,attr"`
	Table *decodeTable
	Chart *decodeChart

	// RawContent is the raw content of the element as it is in the slide
	// XML; it is empty for the graphic frames created with AddTable and
	// AddChart.
	RawContent string `xml:"-"`
	// TableModified is set when the table is modified with the public API
	// (SetTableCell, SetTableCellText): the table is then serialized from
	// the model on save instead of the raw content.
	TableModified bool `xml:"-"`
}

// decodeChart directly maps the chart element of the graphic data (the
// reference to the chart part).
type decodeChart struct {
	ID string `xml:"id,attr"`
}

// tblElementRe matches the table element (tbl, with any namespace prefix) in
// the raw content of the graphic data element.
var tblElementRe = regexp.MustCompile(`<(?:[A-Za-z_][\w.-]*:)?tbl[ >/]`)

// chartElementRe matches the chart reference element (chart, with any
// namespace prefix) in the raw content of the graphic data element.
var chartElementRe = regexp.MustCompile(`<(?:[A-Za-z_][\w.-]*:)?chart[ >/]`)

// UnmarshalXML reads the graphic data element: the uri attribute, the table
// (a:tbl) or the chart reference (c:chart) when it is present, and the raw
// content of the element.
func (dst *decodeGraphicData) UnmarshalXML(d *xml.Decoder, start xml.StartElement) error {
	for _, attr := range start.Attr {
		if attr.Name.Local == "uri" {
			dst.URI = attr.Value
		}
	}

	raw := new(innerXML)
	if err := d.DecodeElement(raw, &start); err != nil {
		return err
	}
	dst.RawContent = raw.Content

	// parse the table or the chart reference from the raw content: the
	// element names use the prefixes of the slide document, the struct tags
	// match by the local name only
	if tblElementRe.MatchString(raw.Content) {
		var wrapped struct {
			Table *decodeTable `xml:"tbl"`
		}
		if err := xml.Unmarshal([]byte("<wrap>"+raw.Content+"</wrap>"), &wrapped); err != nil {
			return err
		}
		dst.Table = wrapped.Table
	} else if chartElementRe.MatchString(raw.Content) {
		var wrapped struct {
			Chart *decodeChart `xml:"chart"`
		}
		if err := xml.Unmarshal([]byte("<wrap>"+raw.Content+"</wrap>"), &wrapped); err != nil {
			return err
		}
		dst.Chart = wrapped.Chart
	}

	return nil
}

// decodeTable directly maps the tbl element of the graphic data: the table
// properties, the grid (the widths of the columns) and the rows.
type decodeTable struct {
	TableProperties *decodeTableProperties `xml:"tblPr"`
	TableGrid       *decodeTableGrid       `xml:"tblGrid"`
	TableRows       []decodeTableRow       `xml:"tr"`
}

type decodeTableProperties struct {
	FirstRow     *int          `xml:"firstRow,attr,omitempty"`
	BandRow      *int          `xml:"bandRow,attr,omitempty"`
	TableStyleID *TableStyleID `xml:"tableStyleId,omitempty"`
}

type decodeTableGrid struct {
	GridCols []decodeGridCol `xml:"gridCol"`
}

type decodeGridCol struct {
	Width *int `xml:"w,attr"`
}

type decodeTableRow struct {
	Height     *int              `xml:"h,attr,omitempty"`
	TableCells []decodeTableCell `xml:"tc"`
}

// decodeTableCell directly maps the tc element of the table row.
type decodeTableCell struct {
	GridSpan            *int                 `xml:"gridSpan,attr,omitempty"`
	RowSpan             *int                 `xml:"rowSpan,attr,omitempty"`
	HMerge              *bool                `xml:"hMerge,attr,omitempty"`
	VMerge              *bool                `xml:"vMerge,attr,omitempty"`
	TextBody            *TextBody            `xml:"txBody"`
	TableCellProperties *TableCellProperties `xml:"tcPr,omitempty"`
}

// GraphicFrame directly maps the p:graphicFrame element of the shape tree:
// the graphic frame of the slide that contains the table (a:tbl).
type encodeGraphicFrame struct {
	NonVisualGraphicFrameProperties *encodeNonVisualGraphicFrameProperties `xml:"p:nvGraphicFramePr"`
	Xfrm                            *encodeXfrm                            `xml:"p:xfrm"`
	Graphic                         *encodeGraphic                         `xml:"a:graphic"`
}

// NonVisualGraphicFrameProperties defines the non-visual properties of the
// graphic frame (p:nvGraphicFramePr).
type encodeNonVisualGraphicFrameProperties struct {
	CommonNonVisualProperties             *encodeCommonNonVisualProperties `xml:"p:cNvPr"`
	CommonNonVisualGraphicFrameProperties *innerXML                        `xml:"p:cNvGraphicFramePr,omitempty"`
	NonVisualProperties                   *innerXML                        `xml:"p:nvPr,omitempty"`
}

// Graphic directly maps the a:graphic element of the graphic frame.
type encodeGraphic struct {
	GraphicData *encodeGraphicData `xml:"a:graphicData"`
}

// GraphicData directly maps the a:graphicData element of the graphic.
type encodeGraphicData struct {
	URI       string           `xml:"-"`
	TableData *encodeTableData `xml:"a:tbl"`
	ChartRef  *ChartRef        `xml:"-"`

	// RawContent is the raw content of the element; on save it is written
	// back as-is when the table is not modified, so the graphic data
	// content that is not modeled is preserved on the round trip.
	RawContent    string `xml:"-"`
	TableModified bool   `xml:"-"`
}

// rawGraphicData is the raw form of the graphic data element: the raw
// content is written as-is.
type rawGraphicData struct {
	URI     string `xml:"uri,attr"`
	Content string `xml:",innerxml"`
}

// MarshalXML writes the graphic data element: the table from the model when
// the table is modified, the chart reference of the new graphic frame from
// the model, the raw content as-is otherwise.
func (g encodeGraphicData) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	start.Name = xml.Name{Local: "a:graphicData"}
	if g.TableData != nil && g.TableModified {
		start.Attr = []xml.Attr{{Name: xml.Name{Local: "uri"}, Value: g.URI}}
		if err := e.EncodeToken(start); err != nil {
			return err
		}
		if err := e.EncodeElement(g.TableData, xml.StartElement{Name: xml.Name{Local: "a:tbl"}}); err != nil {
			return err
		}
		return e.EncodeToken(xml.EndElement{Name: start.Name})
	}
	if g.ChartRef != nil && g.RawContent == "" {
		start.Attr = []xml.Attr{{Name: xml.Name{Local: "uri"}, Value: g.URI}}
		if err := e.EncodeToken(start); err != nil {
			return err
		}
		if err := e.EncodeElement(g.ChartRef, xml.StartElement{Name: xml.Name{Local: "c:chart"}}); err != nil {
			return err
		}
		return e.EncodeToken(xml.EndElement{Name: start.Name})
	}
	return e.EncodeElement(rawGraphicData{URI: g.URI, Content: g.RawContent}, start)
}

// ChartRef defines the c:chart element of the graphic data: the reference
// to the chart part by the relationship id (the r:id attribute). The
// namespaces of the c and the r prefixes are declared inline on the element,
// the same way PowerPoint writes it.
type ChartRef struct {
	XMLNSC string `xml:"xmlns:c,attr"`
	XMLNSR string `xml:"xmlns:r,attr"`
	ID     string `xml:"r:id,attr"`
}

// TableData directly maps the a:tbl element of the graphic data: the table
// properties, the grid (the widths of the columns) and the rows.
type encodeTableData struct {
	TableProperties *encodeTableProperties `xml:"a:tblPr"`
	TableGrid       *encodeTableGrid       `xml:"a:tblGrid"`
	TableRows       []encodeTableRow       `xml:"a:tr"`
}

// TableProperties defines the table properties (a:tblPr) element: the flags
// of the first row and the banded rows, and the id of the table style.
type encodeTableProperties struct {
	FirstRow     *int          `xml:"firstRow,attr,omitempty"`
	BandRow      *int          `xml:"bandRow,attr,omitempty"`
	TableStyleID *TableStyleID `xml:"a:tableStyleId,omitempty"`
}

// TableStyleID defines the a:tableStyleId element of the table properties:
// the id of the built-in table style of PowerPoint.
type TableStyleID struct {
	StyleID string `xml:",chardata"`
}

// TableGrid defines the table grid (a:tblGrid) element: the widths of the
// columns.
type encodeTableGrid struct {
	GridCols []encodeGridCol `xml:"a:gridCol"`
}

// GridCol defines a column of the table grid (a:gridCol) element.
type encodeGridCol struct {
	Width *int `xml:"w,attr"`
}

// TableRow defines a row of the table (a:tr) element.
type encodeTableRow struct {
	Height     *int              `xml:"h,attr,omitempty"`
	TableCells []encodeTableCell `xml:"a:tc"`
}

// TableCell defines a cell of the table (a:tc) element.
type encodeTableCell struct {
	GridSpan            *int                       `xml:"gridSpan,attr,omitempty"`
	RowSpan             *int                       `xml:"rowSpan,attr,omitempty"`
	HMerge              *bool                      `xml:"hMerge,attr,omitempty"`
	VMerge              *bool                      `xml:"vMerge,attr,omitempty"`
	TextBody            *encodeTextBody            `xml:"a:txBody"`
	TableCellProperties *encodeTableCellProperties `xml:"a:tcPr,omitempty"`
}

// TableCellProperties defines the cell properties (a:tcPr) element: the
// borders, the fill and the margins of the cell.
type encodeTableCellProperties struct {
	MarL                         *int             `xml:"marL,attr,omitempty"`
	MarR                         *int             `xml:"marR,attr,omitempty"`
	MarT                         *int             `xml:"marT,attr,omitempty"`
	MarB                         *int             `xml:"marB,attr,omitempty"`
	Anchor                       *string          `xml:"anchor,attr,omitempty"`
	BorderLeft                   *encodeLine      `xml:"a:lnL,omitempty"`
	BorderRight                  *encodeLine      `xml:"a:lnR,omitempty"`
	BorderTop                    *encodeLine      `xml:"a:lnT,omitempty"`
	BorderBottom                 *encodeLine      `xml:"a:lnB,omitempty"`
	DiagonalTopLeftToBottomRight *encodeLine      `xml:"a:lnTlToBr,omitempty"`
	DiagonalBottomLeftToTopRight *encodeLine      `xml:"a:lnBlToTr,omitempty"`
	NoFill                       *NoFill          `xml:"a:noFill,omitempty"`
	SolidFill                    *encodeSolidFill `xml:"a:solidFill,omitempty"`
	GradientFill                 *GradientFill    `xml:"a:gradFill,omitempty"`
	PatternedFill                *PatternedFill   `xml:"a:pattFill,omitempty"`
	GroupFill                    *innerXML        `xml:"a:grpFill,omitempty"`
	Headers                      *innerXML        `xml:"a:headers,omitempty"`
	ExtLst                       *innerXML        `xml:"a:extLst,omitempty"`
}

// newTableCellProperties provides a function to convert the decode table
// cell properties to the cell properties.
func newTableCellProperties(dtcp *TableCellProperties) *encodeTableCellProperties {
	if dtcp == nil {
		return nil
	}

	return &encodeTableCellProperties{
		MarL:                         dtcp.MarL,
		MarR:                         dtcp.MarR,
		MarT:                         dtcp.MarT,
		MarB:                         dtcp.MarB,
		Anchor:                       dtcp.Anchor,
		BorderLeft:                   newLine(dtcp.BorderLeft),
		BorderRight:                  newLine(dtcp.BorderRight),
		BorderTop:                    newLine(dtcp.BorderTop),
		BorderBottom:                 newLine(dtcp.BorderBottom),
		DiagonalTopLeftToBottomRight: newLine(dtcp.DiagonalTopLeftToBottomRight),
		DiagonalBottomLeftToTopRight: newLine(dtcp.DiagonalBottomLeftToTopRight),
		NoFill:                       dtcp.NoFill,
		SolidFill:                    newSolidFill(dtcp.SolidFill),
		GradientFill:                 dtcp.GradientFill,
		PatternedFill:                dtcp.PatternedFill,
		GroupFill:                    dtcp.GroupFill,
		Headers:                      dtcp.Headers,
		ExtLst:                       dtcp.ExtLst,
	}
}

// newTableData provides a function to convert the decode table to the table
// data.
func newTableData(dt *decodeTable) *encodeTableData {
	if dt == nil {
		return nil
	}

	td := &encodeTableData{TableRows: make([]encodeTableRow, len(dt.TableRows))}
	if dt.TableProperties != nil {
		td.TableProperties = &encodeTableProperties{
			FirstRow:     dt.TableProperties.FirstRow,
			BandRow:      dt.TableProperties.BandRow,
			TableStyleID: dt.TableProperties.TableStyleID,
		}
	}
	if dt.TableGrid != nil {
		grid := &encodeTableGrid{GridCols: make([]encodeGridCol, len(dt.TableGrid.GridCols))}
		for i := range dt.TableGrid.GridCols {
			grid.GridCols[i] = encodeGridCol{Width: dt.TableGrid.GridCols[i].Width}
		}
		td.TableGrid = grid
	}
	for i := range dt.TableRows {
		row := &dt.TableRows[i]
		td.TableRows[i] = encodeTableRow{
			Height:     row.Height,
			TableCells: make([]encodeTableCell, len(row.TableCells)),
		}
		for j := range row.TableCells {
			cell := &row.TableCells[j]
			td.TableRows[i].TableCells[j] = encodeTableCell{
				GridSpan:            cell.GridSpan,
				RowSpan:             cell.RowSpan,
				HMerge:              cell.HMerge,
				VMerge:              cell.VMerge,
				TextBody:            newTextBody(cell.TextBody),
				TableCellProperties: newTableCellProperties(cell.TableCellProperties),
			}
		}
	}

	return td
}

// newGraphicFrame provides a function to convert the decode graphic frame to
// the graphic frame.
func newGraphicFrame(dg decodeGraphicFrame) encodeGraphicFrame {
	gf := encodeGraphicFrame{}
	if dg.NonVisualGraphicFrameProperties != nil {
		gf.NonVisualGraphicFrameProperties = &encodeNonVisualGraphicFrameProperties{
			CommonNonVisualProperties:             newCommonNonVisualProperties(dg.NonVisualGraphicFrameProperties.CommonNonVisualProperties),
			CommonNonVisualGraphicFrameProperties: dg.NonVisualGraphicFrameProperties.CommonNonVisualGraphicFrameProperties,
			NonVisualProperties:                   dg.NonVisualGraphicFrameProperties.NonVisualProperties,
		}
	}
	gf.Xfrm = newXfrm(dg.Xfrm)
	if dg.Graphic != nil && dg.Graphic.GraphicData != nil {
		gd := dg.Graphic.GraphicData
		gf.Graphic = &encodeGraphic{
			GraphicData: &encodeGraphicData{
				URI:           gd.URI,
				RawContent:    gd.RawContent,
				TableModified: gd.TableModified,
			},
		}
		if gd.Table != nil {
			gf.Graphic.GraphicData.TableData = newTableData(gd.Table)
		}
		if gd.Chart != nil {
			gf.Graphic.GraphicData.ChartRef = &ChartRef{
				XMLNSC: NameSpaceDrawingMLChart.Value,
				XMLNSR: SourceRelationship.Value,
				ID:     gd.Chart.ID,
			}
		}
	}

	return gf
}

// chartRef returns the chart reference (the c:chart element of the graphic
// data) of the graphic frame, or false when the graphic frame has no chart.
func (gf *decodeGraphicFrame) chartRef() (*decodeChart, bool) {
	if gf.Graphic == nil || gf.Graphic.GraphicData == nil || gf.Graphic.GraphicData.Chart == nil {
		return nil, false
	}
	return gf.Graphic.GraphicData.Chart, true
}
