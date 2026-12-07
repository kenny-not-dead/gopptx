// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import "encoding/xml"

// theme directly maps the theme element in the namespace
// http://schemas.openxmlformats.org/drawingml/2006/main
type theme struct {
	XMLName       xml.Name   `xml:"a:theme"`
	XMLNSa        string     `xml:"xmlns:a,attr"`
	XMLNSr        string     `xml:"xmlns:r,attr"`
	Name          string     `xml:"name,attr"`
	ThemeElements baseStyles `xml:"a:themeElements"`
	// ObjectDefaults is the raw content of the objectDefaults element (the
	// spDef, the lnDef and the txDef elements): it is captured on load and
	// written back as-is on save, so the theme is preserved on the round
	// trip
	ObjectDefaults    *innerXML `xml:"a:objectDefaults,omitempty"`
	ExtraClrSchemeLst *struct{} `xml:"a:extraClrSchemeLst,omitempty"`
}

// baseStyles defines the theme elements: the color scheme, the font scheme
// and the style matrix of the theme.
type baseStyles struct {
	ColorScheme  colorScheme `xml:"a:clrScheme"`
	FontScheme   fontScheme  `xml:"a:fontScheme"`
	FormatScheme styleMatrix `xml:"a:fmtScheme"`
}

// colorScheme defines a set of colors for the theme. The set of colors
// consists of twelve color slots that can each hold a color of choice.
type colorScheme struct {
	Name     string           `xml:"name,attr"`
	Dk1      complexTypeColor `xml:"a:dk1"`
	Lt1      complexTypeColor `xml:"a:lt1"`
	Dk2      complexTypeColor `xml:"a:dk2"`
	Lt2      complexTypeColor `xml:"a:lt2"`
	Accent1  complexTypeColor `xml:"a:accent1"`
	Accent2  complexTypeColor `xml:"a:accent2"`
	Accent3  complexTypeColor `xml:"a:accent3"`
	Accent4  complexTypeColor `xml:"a:accent4"`
	Accent5  complexTypeColor `xml:"a:accent5"`
	Accent6  complexTypeColor `xml:"a:accent6"`
	Hlink    complexTypeColor `xml:"a:hlink"`
	FolHlink complexTypeColor `xml:"a:folHlink"`
}

// complexTypeColor holds the actual color values that are to be applied to a given
// diagram and how those colors are to be applied.
type complexTypeColor struct {
	ScrgbColor  *innerXML    `xml:"a:scrgbClr"`
	SrgbColor   *srgbColor   `xml:"a:srgbClr"`
	HslColor    *innerXML    `xml:"a:hslClr"`
	SystemColor *systemColor `xml:"a:sysClr"`
	SchemeColor *innerXML    `xml:"a:schemeClr"`
	PresetColor *innerXML    `xml:"a:prstClr"`
}

// complexTypeSupplementalFont defines an additional font for the language
// specific fonts in themes.
type complexTypeSupplementalFont struct {
	Script   string `xml:"script,attr"`
	Typeface string `xml:"typeface,attr"`
}

// fontCollection defines the fonts of the font scheme: the Latin, the East
// Asian, the complex script and the per-language fonts.
type fontCollection struct {
	Latin *complexTypeTextFont          `xml:"a:latin"`
	Ea    *complexTypeTextFont          `xml:"a:ea"`
	Cs    *complexTypeTextFont          `xml:"a:cs"`
	Font  []complexTypeSupplementalFont `xml:"a:font"`
}

// fontScheme defines the font scheme within the theme: the major and the
// minor fonts of the theme.
type fontScheme struct {
	Name      string         `xml:"name,attr"`
	MajorFont fontCollection `xml:"a:majorFont"`
	MinorFont fontCollection `xml:"a:minorFont"`
}

// styleMatrix defines the format scheme of the theme: the fill, the line,
// the effect and the background fill style lists.
type styleMatrix struct {
	Name            string          `xml:"name,attr,omitempty"`
	FillStyleList   fillStyleList   `xml:"a:fillStyleLst"`
	LineStyleList   lineStyleList   `xml:"a:lnStyleLst"`
	EffectStyleList effectStyleList `xml:"a:effectStyleLst"`
	BgFillStyleList bgFillStyleList `xml:"a:bgFillStyleLst"`
}

// fillStyleList defines the fill style list of the style matrix (the raw
// content is preserved).
type fillStyleList struct {
	FillStyleLst string `xml:",innerxml"`
}

// lineStyleList defines the line style list of the style matrix (the raw
// content is preserved).
type lineStyleList struct {
	LineStyleList string `xml:",innerxml"`
}

// effectStyleList defines the effect style list of the style matrix (the
// raw content is preserved).
type effectStyleList struct {
	EffectStyleLst string `xml:",innerxml"`
}

// bgFillStyleList defines the background fill style list of the style
// matrix (the raw content is preserved).
type bgFillStyleList struct {
	BgFillStyleLst string `xml:",innerxml"`
}

// systemColor element specifies a color bound to predefined operating system
// elements.
type systemColor struct {
	Val     string `xml:"val,attr"`
	LastClr string `xml:"lastClr,attr"`
}

// decodeTheme defines the structure used to parse the a:theme element for the
// theme.
type decodeTheme struct {
	XMLName       xml.Name         `xml:"http://schemas.openxmlformats.org/drawingml/2006/main theme"`
	Name          string           `xml:"name,attr"`
	ThemeElements decodeBaseStyles `xml:"themeElements"`
	// ObjectDefaults is the raw content of the objectDefaults element: it is
	// captured on load and written back as-is on save, so the theme is
	// preserved on the round trip
	ObjectDefaults    *innerXML `xml:"objectDefaults,omitempty"`
	ExtraClrSchemeLst *struct{} `xml:"extraClrSchemeLst,omitempty"`
}

// decodeBaseStyles defines the structure used to parse the theme elements for a
// theme, and is the workhorse of the theme.
type decodeBaseStyles struct {
	ColorScheme  decodeColorScheme `xml:"clrScheme"`
	FontScheme   decodeFontScheme  `xml:"fontScheme"`
	FormatScheme decodeStyleMatrix `xml:"fmtScheme"`
}

// decodeColorScheme defines the structure used to parse a set of colors for the
// theme.
type decodeColorScheme struct {
	Name     string                 `xml:"name,attr"`
	Dk1      decodeComplexTypeColor `xml:"dk1"`
	Lt1      decodeComplexTypeColor `xml:"lt1"`
	Dk2      decodeComplexTypeColor `xml:"dk2"`
	Lt2      decodeComplexTypeColor `xml:"lt2"`
	Accent1  decodeComplexTypeColor `xml:"accent1"`
	Accent2  decodeComplexTypeColor `xml:"accent2"`
	Accent3  decodeComplexTypeColor `xml:"accent3"`
	Accent4  decodeComplexTypeColor `xml:"accent4"`
	Accent5  decodeComplexTypeColor `xml:"accent5"`
	Accent6  decodeComplexTypeColor `xml:"accent6"`
	Hlink    decodeComplexTypeColor `xml:"hlink"`
	FolHlink decodeComplexTypeColor `xml:"folHlink"`
}

// decodeFontScheme defines the structure used to parse font scheme within the
// theme.
type decodeFontScheme struct {
	Name      string               `xml:"name,attr"`
	MajorFont decodeFontCollection `xml:"majorFont"`
	MinorFont decodeFontCollection `xml:"minorFont"`
}

// decodeFontCollection defines the structure used to parse a major and minor
// font which is used in the font scheme.
type decodeFontCollection struct {
	Latin *complexTypeTextFont          `xml:"latin"`
	Ea    *complexTypeTextFont          `xml:"ea"`
	Cs    *complexTypeTextFont          `xml:"cs"`
	Font  []complexTypeSupplementalFont `xml:"font"`
}

// decodeComplexTypeColor directly maps the color choice of the theme
// colors (the srgbClr, the sysClr and the other color elements).
type decodeComplexTypeColor struct {
	ScrgbColor  *innerXML    `xml:"scrgbClr"`
	SrgbColor   *srgbColor   `xml:"srgbClr"`
	HslColor    *innerXML    `xml:"hslClr"`
	SystemColor *systemColor `xml:"sysClr"`
	SchemeColor *innerXML    `xml:"schemeClr"`
	PresetColor *innerXML    `xml:"prstClr"`
}

// decodeStyleMatrix directly maps the fmtScheme element of the theme (the
// style matrix).
type decodeStyleMatrix struct {
	Name            string          `xml:"name,attr,omitempty"`
	FillStyleList   fillStyleList   `xml:"fillStyleLst"`
	LineStyleList   lineStyleList   `xml:"lnStyleLst"`
	EffectStyleList effectStyleList `xml:"effectStyleLst"`
	BgFillStyleList bgFillStyleList `xml:"bgFillStyleLst"`
}

// srgbColor directly maps the val element with string data type as an
// attribute.
type srgbColor struct {
	Val *string `xml:"val,attr"`
}

type complexTypeTextFont struct {
	Typeface    string `xml:"typeface,attr"`
	Panose      string `xml:"panose,attr,omitempty"`
	PitchFamily string `xml:"pitchFamily,attr,omitempty"`
	Charset     string `xml:"charset,attr,omitempty"`
}
