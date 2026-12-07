// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"sync"

	"golang.org/x/net/html/charset"
)

// File defines a presentation file (.pptx): the package of the file (the
// parts of the zip archive, the Pkg field), the presentation of the file
// (the slides, the slide layouts and the slide masters, the Presentation
// field), the theme of the file (the Theme field) and the options of the
// file.
//
// The file is created by the NewFile function (the new file from the default
// template of the presentation) or opened by the OpenFile or the OpenReader
// function (the populated file). The parts of the opened file (the slides,
// the slide layouts, the slide masters, the notes slides and the theme) are
// read from the file when they are first requested by the API of the library
// (the lazy reading of the parts), so the big file can be opened and
// modified without the reading of the whole file.
//
// The file must be closed by the Close function after the work with the file
// is finished, the same way the os.File is closed. The file is saved to the
// origin path by the Save function and to the given path by the SaveAs
// function.
type File struct {
	mu                            sync.Mutex
	checked                       sync.Map
	zip64Entries                  []string
	options                       *Options
	tempFiles                     sync.Map
	slideMap                      map[int]string
	xmlAttr                       sync.Map
	xmlHeader                     sync.Map
	originalContentTypeExtensions []string
	// CharsetReader is the function that resolves the charset of the XML
	// part of the file by the charset name (the default is the
	// charset.NewReaderLabel function of the
	// golang.org/x/net/html/charset package).
	CharsetReader func(charset string, input io.Reader) (rdr io.Reader, err error)
	// ContentTypes is the content types part ([Content_Types].xml) of the
	// file: the content types of the parts of the file.
	ContentTypes *contentTypes
	// Path is the path of the file opened by the OpenFile function. The
	// Save function saves the file to the origin path.
	Path string
	// Pkg is the package of the file: the parts of the zip archive of the
	// presentation (the XML parts, the rels parts, the media parts and the
	// other parts), keyed by the path of the part in the archive.
	Pkg sync.Map
	// Presentation is the presentation part (ppt/presentation.xml) of the
	// file: the slides, the slide masters and the slide layouts of the
	// file.
	Presentation *decodePresentation
	// Relationships is the relationships of the file: the rels parts of
	// the file (the .rels files of the package), keyed by the path of the part.
	Relationships sync.Map
	// Slide is the cache of the slides of the file, keyed by the path of
	// the slide part in the archive.
	Slide sync.Map
	// SlideCount is the number of the slides of the file.
	SlideCount int
	// NotesSlides is the cache of the notes slides of the file, keyed by
	// the path of the notes slide part in the archive.
	NotesSlides sync.Map
	// Theme is the theme part (ppt/theme/theme1.xml) of the file.
	Theme *decodeTheme
	// ZipWriter is the factory of the zip writer used by the Save and the
	// SaveAs functions (the default is the zip.NewWriter function of the
	// archive/zip package).
	ZipWriter func(io.Writer) ZipWriter
}

// ZipWriter defines an interface for writing files to a ZIP archive. It
// provides methods to create new files within the archive, add files from a
// filesystem, and close the archive when writing is complete.
type ZipWriter interface {
	Create(name string) (io.Writer, error)
	AddFS(fsys fs.FS) error
	Close() error
}

// Options defines the options of the presentation file: the limits of the
// size of the content of the zip archive of the presentation (the
// protection from the zip bomb) of the whole archive (the UnzipSizeLimit
// field) and of the single XML part of the archive (the
// UnzipXMLSizeLimit field).
type Options struct {
	// UnzipSizeLimit is the max total size of the content of the zip
	// archive of the presentation (the default is the UnzipSizeLimit
	// constant, 1000 MB).
	UnzipSizeLimit int64
	// UnzipXMLSizeLimit is the max size of the single XML part of the zip
	// archive of the presentation (the default is the StreamChunkSize
	// constant, 16 MB).
	UnzipXMLSizeLimit int64
}

// OpenFile provides a function to open the presentation file by the given
// name and returns the populated file: the package of the presentation (the
// parts of the file), the slides, the layouts, the masters, the notes slides
// and the theme are read from the file when they are first requested by the
// API of the library (the lazy reading of the parts).
//
// The file must be closed by the Close function after the work with the
// file is finished, the same way the os.File is closed.
func OpenFile(filename string, opts ...Options) (*File, error) {
	file, err := os.Open(filepath.Clean(filename))
	if err != nil {
		return nil, err
	}
	f, err := OpenReader(file, opts...)
	if err != nil {
		if closeErr := file.Close(); closeErr != nil {
			return f, closeErr
		}
		return f, err
	}
	f.Path = filename
	return f, file.Close()
}

// newFile is object builder
func newFile() *File {
	return &File{
		options:       &Options{UnzipSizeLimit: UnzipSizeLimit, UnzipXMLSizeLimit: StreamChunkSize},
		xmlAttr:       sync.Map{},
		checked:       sync.Map{},
		slideMap:      make(map[int]string),
		Slide:         sync.Map{},
		tempFiles:     sync.Map{},
		CharsetReader: charset.NewReaderLabel,
		ZipWriter:     func(w io.Writer) ZipWriter { return zip.NewWriter(w) },
	}
}

// checkOpenReaderOptions checks and validates the values of the options of
// the file for the open reader.
func (f *File) checkOpenReaderOptions() error {
	if f.options.UnzipSizeLimit == 0 {
		f.options.UnzipSizeLimit = max(f.options.UnzipXMLSizeLimit, UnzipSizeLimit)
	}
	if f.options.UnzipXMLSizeLimit == 0 {
		f.options.UnzipXMLSizeLimit = min(f.options.UnzipSizeLimit, StreamChunkSize)
	}
	if f.options.UnzipXMLSizeLimit > f.options.UnzipSizeLimit {
		return ErrOptionsUnzipSizeLimit
	}
	return nil
}

// OpenReader provides a function to read the data stream of the presentation
// (the content of the .pptx file) from the given io.Reader and returns the
// populated file, the same way the OpenFile function does it.
func OpenReader(r io.Reader, opts ...Options) (*File, error) {
	b, err := io.ReadAll(r)
	if err != nil {
		return nil, err
	}
	f := newFile()
	f.options = f.getOptions(opts...)
	if err = f.checkOpenReaderOptions(); err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		return nil, err
	}

	file, slideCount, err := f.ReadZipReader(zr)
	if err != nil {
		return nil, err
	}

	f.SlideCount = slideCount
	for k, v := range file {
		f.Pkg.Store(k, v)
	}

	f.slideMap, err = f.getSlideMap()
	if err != nil {
		return f, err
	}

	f.Theme, err = f.themeReader()
	return f, err
}

// getOptions provides a function to parse the optional settings for open
// and reading presentation.
func (f *File) getOptions(opts ...Options) *Options {
	options := f.options
	for _, opt := range opts {
		options = &opt
	}
	return options
}

// Creates new XML decoder with charset reader.
func (f *File) xmlNewDecoder(rdr io.Reader) (ret *xml.Decoder) {
	ret = xml.NewDecoder(rdr)
	ret.CharsetReader = f.CharsetReader
	return
}

// slideReader provides a function to get the parsed Slide by slide name.
func (f *File) slideReader(slideID int) (slide *decodeSlide, err error) {
	var (
		path string
		ok   bool
	)

	if path, ok = f.getSlideXMLPath(slideID); !ok {
		err = ErrSlideNotExist{slideID}
		return
	}
	if s, ok := f.Slide.Load(path); ok && s != nil {
		slide = s.(*decodeSlide)
		return
	}

	slide = new(decodeSlide)
	if attrs, ok := f.xmlAttr.Load(path); !ok {
		d := f.xmlNewDecoder(bytes.NewReader(f.readBytes(path)))
		if attrs == nil {
			attrs = []xml.Attr{}
		}
		attrs = append(attrs.([]xml.Attr), getRootElement(d)...)
		f.xmlAttr.Store(path, attrs)
	}
	if err = f.xmlNewDecoder(bytes.NewReader(f.readBytes(path))).
		Decode(slide); err != nil && err != io.EOF {
		return
	}
	err = nil
	if _, ok = f.checked.Load(path); !ok {
		f.checked.Store(path, true)
	}
	f.Slide.Store(path, slide)

	return
}

// addRels provides a function to add relationships by given XML path,
// relationship type, target and target mode.
func (f *File) addRels(relPath, relType, target, targetMode string) int {
	uniqPart := map[string]string{
		SourceRelationshipCustomProperties: "/docProps/custom.xml",
	}
	rels, _ := f.relsReader(relPath)
	if rels == nil {
		rels = &relationships{}
	}
	rels.mu.Lock()
	defer rels.mu.Unlock()
	var rID int
	for idx, rel := range rels.Relationships {
		ID, _ := strconv.Atoi(strings.TrimPrefix(rel.ID, "rId"))
		if ID > rID {
			rID = ID
		}
		if relType == rel.Type {
			if partName, ok := uniqPart[rel.Type]; ok {
				rels.Relationships[idx].Target = partName
				return rID
			}
		}
	}
	rID++
	var ID bytes.Buffer
	ID.WriteString("rId")
	ID.WriteString(strconv.Itoa(rID))
	rels.Relationships = append(rels.Relationships, relationship{
		ID:         ID.String(),
		Type:       relType,
		Target:     target,
		TargetMode: targetMode,
	})
	f.Relationships.Store(relPath, rels)
	return rID
}
