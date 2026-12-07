// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"fmt"
)

// defaultTableStyleID is the id of the default table style of PowerPoint
// ("Medium Style 2 - Accent 1"): the accent fill of the first row and the
// banded rows.
const defaultTableStyleID = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"

// TableData defines the table (a:tbl element) of the graphic data: the
// table properties, the table grid (the widths of the columns) and the
// table rows.
type TableData struct {
	TableProperties *TableProperties
	TableGrid       *TableGrid
	TableRows       []TableRow
}

// TableProperties defines the table properties (a:tblPr element): the flags
// of the first row (the firstRow attribute, 1 when the style of the first
// row is applied) and of the banded rows (the bandRow attribute), and the
// id of the table style (the a:tableStyleId element, the id of the built-in
// table style of PowerPoint).
type TableProperties struct {
	FirstRow     *int
	BandRow      *int
	TableStyleID *TableStyleID
}

// TableGrid defines the table grid (a:tblGrid element): the widths of the
// columns of the table (the a:gridCol elements, in EMU).
type TableGrid struct {
	GridCols []GridCol
}

// GridCol defines a column of the table grid (a:gridCol element): the width
// of the column (the w attribute, in EMU).
type GridCol struct {
	Width *int
}

// TableRow defines a row of the table (a:tr element): the height of the row
// (the h attribute, in EMU) and the cells of the row (the a:tc elements).
type TableRow struct {
	Height     *int
	TableCells []TableCell
}

// TableCell defines a cell of the table (a:tc element): the merge of the
// cell (the gridSpan, the rowSpan, the hMerge and the vMerge attributes,
// the cell is merged with the cell on the right, on the bottom, on the left
// or on the top), the text body of the cell and the cell properties.
type TableCell struct {
	GridSpan            *int
	RowSpan             *int
	HMerge              *bool
	VMerge              *bool
	TextBody            *TextBody
	TableCellProperties *TableCellProperties
}

// TableCellProperties defines the properties of the table cell (a:tcPr
// element): the margins (in EMU), the vertical anchor ("t", "ctr" or "b"),
// the borders and the fill of the cell. The nil fields are not written: the
// cell keeps the formatting of the table style. The explicit properties are
// rendered by every viewer, the table style of PowerPoint is not (the
// viewers other than PowerPoint show the table without the style
// formatting).
type TableCellProperties struct {
	// MarL, MarR, MarT, MarB are the left, the right, the top and the
	// bottom margins of the cell in EMU.
	MarL *int `xml:"marL,attr,omitempty"`
	MarR *int `xml:"marR,attr,omitempty"`
	MarT *int `xml:"marT,attr,omitempty"`
	MarB *int `xml:"marB,attr,omitempty"`
	// Anchor is the vertical anchor of the cell text: "t" (the top), "ctr"
	// (the center) or "b" (the bottom).
	Anchor *string `xml:"anchor,attr,omitempty"`
	// BorderLeft, BorderRight, BorderTop, BorderBottom are the borders of
	// the cell.
	BorderLeft   *Line `xml:"lnL,omitempty"`
	BorderRight  *Line `xml:"lnR,omitempty"`
	BorderTop    *Line `xml:"lnT,omitempty"`
	BorderBottom *Line `xml:"lnB,omitempty"`
	// DiagonalTopLeftToBottomRight, DiagonalBottomLeftToTopRight are the
	// diagonal borders of the cell.
	DiagonalTopLeftToBottomRight *Line `xml:"lnTlToBr,omitempty"`
	DiagonalBottomLeftToTopRight *Line `xml:"lnBlToTr,omitempty"`
	// NoFill, SolidFill, GradientFill, PatternedFill, GroupFill are the
	// fill of the cell (one of them).
	NoFill        *NoFill        `xml:"noFill,omitempty"`
	SolidFill     *SolidFill     `xml:"solidFill,omitempty"`
	GradientFill  *GradientFill  `xml:"gradFill,omitempty"`
	PatternedFill *PatternedFill `xml:"pattFill,omitempty"`
	GroupFill     *innerXML      `xml:"grpFill,omitempty"`
	// Headers, ExtLst are preserved as-is.
	Headers *innerXML `xml:"headers,omitempty"`
	ExtLst  *innerXML `xml:"extLst,omitempty"`
}

// TableOptions can be passed to AddTable to set the number of rows and
// columns, the name, the position and the size of the new table. By default
// (the zero values of the position and the size) the table is centered on
// the slide, taking 80% of the slide size.
type TableOptions struct {
	// Rows is the number of rows of the table, required.
	Rows int
	// Cols is the number of columns of the table, required.
	Cols int
	// Name is the name of the graphic frame (the name attribute of the
	// p:cNvPr element), by default "Table <id>".
	Name string
	// OffsetX, OffsetY are the x and the y offsets of the table in EMU.
	OffsetX int
	OffsetY int
	// Width, Height are the width and the height of the table in EMU.
	Width  int
	Height int
}

// AddTable provides a function to add a table to the slide by the given
// slide id and returns the id of the table in the slide after it is
// appended. The table is created in the graphic frame (p:graphicFrame) with
// the default table style of PowerPoint, the columns and the rows have
// equal widths and heights, and the cells are empty. The new graphic frame
// is appended to the end of the shape tree: it is drawn above the existing
// shapes of the slide.
//
//	tableID, err := f.AddTable(slideID, &gopptx.TableOptions{
//		Rows: 3,
//		Cols: 3,
//	})
func (f *File) AddTable(slideID int, opts *TableOptions) (int, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return -1, err
	}

	var o TableOptions
	if opts != nil {
		o = *opts
	}
	if o.Rows <= 0 || o.Cols <= 0 {
		return -1, ErrTableInvalidSize
	}

	// the table id must be unique in the whole shape tree (sp + pic +
	// cxnSp + graphicFrame), the same way AddImage and CreateShape allocate
	// shape ids
	tableID := f.nextShapeID(slide)

	offset, extents := f.tableLayout(o)

	width := extents.CX / o.Cols
	height := extents.CY / o.Rows
	one := 1
	table := &decodeTable{
		TableProperties: &decodeTableProperties{
			FirstRow:     &one,
			BandRow:      &one,
			TableStyleID: &TableStyleID{StyleID: defaultTableStyleID},
		},
		TableGrid: &decodeTableGrid{GridCols: make([]decodeGridCol, o.Cols)},
		TableRows: make([]decodeTableRow, o.Rows),
	}
	for c := range table.TableGrid.GridCols {
		table.TableGrid.GridCols[c] = decodeGridCol{Width: &width}
	}
	for r := range table.TableRows {
		row := &table.TableRows[r]
		row.Height = &height
		row.TableCells = make([]decodeTableCell, o.Cols)
		for c := range row.TableCells {
			cell := &row.TableCells[c]
			anchor := "ctr"
			cell.TextBody = &TextBody{
				BodyProperties: &BodyProperties{Anchor: &anchor},
				ListStyle:      &struct{}{},
				Paragraph: []Paragraph{{
					EndParagraphRunProperties: &RunProperties{Lang: "en-US"},
				}},
			}
			cell.TableCellProperties = &TableCellProperties{}
		}
	}

	name := o.Name
	if name == "" {
		name = fmt.Sprintf("Table %d", tableID)
	}

	graphicFrame := decodeGraphicFrame{
		NonVisualGraphicFrameProperties: &decodeNonVisualGraphicFrameProperties{
			CommonNonVisualProperties: &decodeCommonNonVisualProperties{
				ID:   tableID,
				Name: name,
			},
			// the graphic frame locks element and the non-visual properties
			// element are written the same way PowerPoint writes them
			CommonNonVisualGraphicFrameProperties: &innerXML{Content: `<a:graphicFrameLocks noGrp="1"/>`},
			NonVisualProperties:                   &innerXML{},
		},
		Xfrm: &Xfrm{
			Offset:  &offset,
			Extents: &extents,
		},
		Graphic: &decodeGraphic{
			GraphicData: &decodeGraphicData{
				URI:           graphicDataURITable,
				Table:         table,
				TableModified: true,
			},
		},
	}

	// the new graphic frame is appended to the end of the shape tree: it is
	// drawn above the existing shapes of the slide
	slide.CommonSlideData.ShapeTree.Children = append(
		slide.CommonSlideData.ShapeTree.Children,
		decodeShapeTreeChild{GraphicFrame: &graphicFrame},
	)

	return tableID, nil
}

// GetTables provides a function to get the tables of the slide by the given
// slide id, in the document order of the shape tree. The tables are the
// graphic frames (p:graphicFrame) with the table (a:tbl), returned by value:
// edits of the returned slice do not affect the slide.
func (f *File) GetTables(slideID int) ([]GraphicFrame, error) {
	var tables []GraphicFrame
	slide, err := f.slideReader(slideID)
	if err != nil {
		return tables, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		child := &slide.CommonSlideData.ShapeTree.Children[i]
		if child.GraphicFrame == nil {
			continue
		}
		if _, ok := child.GraphicFrame.tableData(); !ok {
			continue
		}
		tables = append(tables, toGraphicFrame(*child.GraphicFrame))
	}

	return tables, nil
}

// GetTable provides a function to get the table of the slide by the given
// slide id and table id (the id attribute of the p:cNvPr element of the
// graphic frame that contains the table), the same way GetShapes returns
// the shapes: the graphic frame is returned by value.
func (f *File) GetTable(slideID, tableID int) (GraphicFrame, error) {
	gf, err := f.tableGraphicFrame(slideID, tableID)
	if err != nil {
		return GraphicFrame{}, err
	}
	return toGraphicFrame(*gf), nil
}

// SetTableCell provides a function to set the text body of the cell of the
// table by the given slide id, table id, the row and the column of the cell
// (both start from 0).
func (f *File) SetTableCell(slideID, tableID, row, col int, textBody TextBody) error {
	gf, err := f.tableGraphicFrame(slideID, tableID)
	if err != nil {
		return err
	}
	table, ok := gf.tableData()
	if !ok {
		return ErrTableNotExist{tableID}
	}
	if row < 0 || row >= len(table.TableRows) ||
		col < 0 || col >= len(table.TableRows[row].TableCells) {
		return ErrTableCellInvalid{row, col}
	}

	if textBody.BodyProperties == nil {
		textBody.BodyProperties = &BodyProperties{}
	}
	table.TableRows[row].TableCells[col].TextBody = &textBody
	gf.markTableModified()

	return nil
}

// SetTableCellText provides a function to set the text of the cell of the
// table by the given slide id, table id, the row and the column of the cell
// (both start from 0): the cell text is replaced by a single paragraph with
// a single run, keeping the body properties and the list style of the cell.
func (f *File) SetTableCellText(slideID, tableID, row, col int, text string) error {
	gf, err := f.tableGraphicFrame(slideID, tableID)
	if err != nil {
		return err
	}
	table, ok := gf.tableData()
	if !ok {
		return ErrTableNotExist{tableID}
	}
	if row < 0 || row >= len(table.TableRows) ||
		col < 0 || col >= len(table.TableRows[row].TableCells) {
		return ErrTableCellInvalid{row, col}
	}

	cell := &table.TableRows[row].TableCells[col]
	var (
		bodyProps *BodyProperties
		listStyle *struct{}
	)
	if cell.TextBody != nil {
		bodyProps = cell.TextBody.BodyProperties
		listStyle = cell.TextBody.ListStyle
	}
	if bodyProps == nil {
		bodyProps = &BodyProperties{}
	}
	if listStyle == nil {
		listStyle = &struct{}{}
	}
	cell.TextBody = &TextBody{
		BodyProperties: bodyProps,
		ListStyle:      listStyle,
		Paragraph: []Paragraph{{
			Runs: []Runs{{Text: text}},
		}},
	}
	gf.markTableModified()

	return nil
}

// SetTableCellProperties provides a function to set the properties (the
// a:tcPr element: the borders, the fill and the margins) of the cell of the
// table by the given slide id, table id, the row and the column of the cell
// (both start from 0). The nil fields of the properties are not written: the
// cell keeps the formatting of the table style.
func (f *File) SetTableCellProperties(slideID, tableID, row, col int, props TableCellProperties) error {
	gf, err := f.tableGraphicFrame(slideID, tableID)
	if err != nil {
		return err
	}
	table, ok := gf.tableData()
	if !ok {
		return ErrTableNotExist{tableID}
	}
	if row < 0 || row >= len(table.TableRows) ||
		col < 0 || col >= len(table.TableRows[row].TableCells) {
		return ErrTableCellInvalid{row, col}
	}

	table.TableRows[row].TableCells[col].TableCellProperties = &props
	gf.markTableModified()

	return nil
}

// DeleteTable provides a function to delete the table from the slide by the
// given slide id and table id.
func (f *File) DeleteTable(slideID, tableID int) error {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return err
	}

	children := slide.CommonSlideData.ShapeTree.Children

	deleteIndex := -1
	for i := range children {
		child := &children[i]
		if child.GraphicFrame == nil ||
			child.GraphicFrame.NonVisualGraphicFrameProperties == nil ||
			child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties == nil {
			continue
		}
		if child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties.ID == tableID {
			deleteIndex = i
			break
		}
	}

	if deleteIndex == -1 {
		return ErrTableNotExist{tableID}
	}

	slide.CommonSlideData.ShapeTree.Children = append(children[:deleteIndex], children[deleteIndex+1:]...)

	return nil
}

// getGraphicFrames returns the graphic frames of the slide, in the document
// order.
func (ds *decodeSlide) getGraphicFrames() []decodeGraphicFrame {
	var frames []decodeGraphicFrame
	for i := range ds.CommonSlideData.ShapeTree.Children {
		if child := ds.CommonSlideData.ShapeTree.Children[i].GraphicFrame; child != nil {
			frames = append(frames, *child)
		}
	}

	return frames
}

// tableGraphicFrame provides a function to get the graphic frame that
// contains the table by the given slide id and table id (the id attribute of
// the p:cNvPr element of the graphic frame).
func (f *File) tableGraphicFrame(slideID, tableID int) (*decodeGraphicFrame, error) {
	slide, err := f.slideReader(slideID)
	if err != nil {
		return nil, err
	}

	for i := range slide.CommonSlideData.ShapeTree.Children {
		child := &slide.CommonSlideData.ShapeTree.Children[i]
		if child.GraphicFrame == nil ||
			child.GraphicFrame.NonVisualGraphicFrameProperties == nil ||
			child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties == nil {
			continue
		}
		if child.GraphicFrame.NonVisualGraphicFrameProperties.CommonNonVisualProperties.ID == tableID {
			return child.GraphicFrame, nil
		}
	}

	return nil, ErrTableNotExist{tableID}
}

// tableData returns the table data (the a:tbl element of the graphic data)
// of the graphic frame, or false when the graphic frame has no table.
func (gf *decodeGraphicFrame) tableData() (*decodeTable, bool) {
	if gf.Graphic == nil || gf.Graphic.GraphicData == nil || gf.Graphic.GraphicData.Table == nil {
		return nil, false
	}
	return gf.Graphic.GraphicData.Table, true
}

// markTableModified sets the flag on the graphic data of the graphic frame,
// so the table is serialized from the model on save (instead of the raw
// content captured on load).
func (gf *decodeGraphicFrame) markTableModified() {
	gf.Graphic.GraphicData.TableModified = true
}

// tableLayout provides a function to calculate the offset and the extents
// (in EMU) of the new table, the same way frameLayout does it for the
// graphic frames.
func (f *File) tableLayout(o TableOptions) (Offset, Extents) {
	return f.frameLayout(o.OffsetX, o.OffsetY, o.Width, o.Height)
}
