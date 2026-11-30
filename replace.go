// Copyright 2026 kenny-not-dead. All rights reserved.
// Use of this source code is governed by a BSD-style license
// that can be found in the LICENSE file.
//
// Package gopptx provides functionality to create and manipulate PowerPoint
// (.pptx) files in Go, using the Office Open XML (ECMA-376) format.

package gopptx

import (
	"strings"
)

// ReplaceSlideText provides a function to replace all the occurrences of the
// old text with the new text in the text runs of the shapes of the slide by
// the given slide id: an occurrence can span the runs of a paragraph (the
// placeholder can be split between the runs), the runs of the occurrence are
// merged into a single run with the new text (the run properties of the first
// run of the occurrence are kept), and the occurrence is not replaced when it
// crosses a line break (a:br) or a field (a:fld) of the paragraph or the
// boundary of a paragraph. The other parts of the shape (the paragraph
// properties, the body properties, the fields and so on) are kept. It returns
// the number of the replaced occurrences.
//
//	n, err := f.ReplaceSlideText(256, "{{title}}", "The Title")
func (f *File) ReplaceSlideText(slideID int, old, new string) (int, error) {
	if old == "" {
		return 0, nil
	}

	slide, err := f.slideReader(slideID)
	if err != nil {
		return 0, err
	}

	return replaceInShapeTree(slide.CommonSlideData.ShapeTree.Children, old, new), nil
}

// ReplaceText provides a function to replace all the occurrences of the old
// text with the new text in the text runs of the shapes of all the slides of
// the presentation (the same replacement the method ReplaceSlideText does).
// It returns the number of the replaced occurrences.
//
//	n, err := f.ReplaceText("{{title}}", "The Title")
func (f *File) ReplaceText(old, new string) (int, error) {
	if old == "" {
		return 0, nil
	}

	count := 0
	for _, slideID := range f.GetSlideList() {
		n, err := f.ReplaceSlideText(slideID, old, new)
		if err != nil {
			return count, err
		}
		count += n
	}

	return count, nil
}

// replaceInShapeTree provides a function to replace the text in the text
// bodies of the shapes of the shape tree (the groups of the shape tree are
// included, nested).
func replaceInShapeTree(children []decodeShapeTreeChild, old, new string) int {
	count := 0
	for i := range children {
		child := &children[i]
		if child.Shape != nil && child.Shape.TextBody != nil {
			for j := range child.Shape.TextBody.Paragraph {
				count += replaceParagraphRun(&child.Shape.TextBody.Paragraph[j], old, new)
			}
		}
		if child.GroupShape != nil {
			count += replaceInShapeTree(child.GroupShape.Children, old, new)
		}
	}

	return count
}

// paragraphRunSpan is the span of a run in the text of the paragraph (the
// text of the runs in the document order of the paragraph): the index of the
// run in the paragraph, the index of the entry of the run in the document
// order of the paragraph, and the start and the end of the span in the text
// of the paragraph.
type paragraphRunSpan struct {
	runIdx   int
	entryIdx int
	start    int
	end      int
}

// paragraphOccurrence is an occurrence of the old text in the text of the
// paragraph: the start and the end of the occurrence in the text of the
// paragraph (the runs between the first and the last run of the occurrence
// are consecutive in the document order of the paragraph, the occurrence does
// not cross a line break or a field).
type paragraphOccurrence struct {
	start int
	end   int
}

// replaceParagraphRun provides a function to replace all the occurrences of
// the old text with the new text in the text runs of the paragraph: the text
// of the paragraph is the text of the runs in the document order of the
// paragraph (the line breaks and the fields have no text), an occurrence can
// span the runs (the new text is set in the first run of the occurrence, the
// run properties of the first run of the occurrence are kept, and the runs
// fully consumed by the occurrence are dropped), and the occurrence is not
// replaced when it crosses a line break (a:br) or a field (a:fld) of the
// paragraph. It returns the number of the replaced occurrences.
func replaceParagraphRun(p *DecodeParagraph, old, new string) int {
	order := p.paragraphOrderEntries()

	// the text of the paragraph: the spans of the runs in the document
	// order of the paragraph
	var spans []paragraphRunSpan
	var sb strings.Builder
	for i, entry := range order {
		if entry.kind != paragraphOrderRun {
			continue
		}
		run := p.Runs[entry.index]
		sb.WriteString(run.Text)
		spans = append(spans, paragraphRunSpan{
			runIdx:   entry.index,
			entryIdx: i,
			start:    sb.Len() - len(run.Text),
			end:      sb.Len(),
		})
	}
	full := sb.String()

	// the occurrences of the old text in the text of the paragraph: an
	// occurrence is replaced when the runs between the first and the last
	// run of the occurrence are consecutive in the document order of the
	// paragraph (the occurrence does not cross a line break or a field)
	findSpan := func(pos int) int {
		for i := range spans {
			if pos >= spans[i].start && pos < spans[i].end {
				return i
			}
		}
		return -1
	}
	var occurrences []paragraphOccurrence
	for pos := 0; pos+len(old) <= len(full); {
		idx := strings.Index(full[pos:], old)
		if idx < 0 {
			break
		}
		start := pos + idx
		end := start + len(old)
		first := findSpan(start)
		last := findSpan(end - 1)
		if first >= 0 && last >= first &&
			spans[last].entryIdx-spans[first].entryIdx == last-first {
			occurrences = append(occurrences, paragraphOccurrence{start: start, end: end})
		}
		pos = end
	}
	if len(occurrences) == 0 {
		return 0
	}

	// the new text of each run: the occurrences are applied in the text
	// order, the new text is inserted at the first run of the occurrence (the
	// run properties of the first run are kept), and the text of the run
	// consumed by the occurrence (the runs between the first and the last run
	// of the occurrence) is dropped
	newTextAt := make([]string, len(order))
	consumed := make([]bool, len(order))
	a := 0 // the index of the first occurrence that can overlap the run
	for si := range spans {
		sp := &spans[si]
		t := p.Runs[sp.runIdx].Text
		for a < len(occurrences) && occurrences[a].end <= sp.start {
			a++
		}
		var out strings.Builder
		cursor := 0
		for k := a; k < len(occurrences) && occurrences[k].start < sp.end; k++ {
			o := &occurrences[k]
			localStart := o.start - sp.start
			if localStart < 0 {
				localStart = 0
			}
			localEnd := o.end - sp.start
			if localEnd > len(t) {
				localEnd = len(t)
			}
			out.WriteString(t[cursor:localStart])
			if o.start >= sp.start {
				out.WriteString(new)
			}
			cursor = localEnd
			consumed[sp.entryIdx] = true
		}
		out.WriteString(t[cursor:])
		newTextAt[sp.entryIdx] = out.String()
	}

	// the children of the paragraph are rebuilt in the document order of the
	// paragraph, the runs fully consumed by the occurrence (the empty text)
	// are dropped
	newRuns := make([]DecodeRuns, 0, len(p.Runs))
	newBrs := make([]DecodeBr, 0, len(p.Breaks))
	newFlds := make([]DecodeField, 0, len(p.Field))
	newOrder := make([]paragraphOrderEntry, 0, len(order))
	for i, entry := range order {
		switch entry.kind {
		case paragraphOrderRun:
			if consumed[i] && newTextAt[i] == "" {
				continue
			}
			run := p.Runs[entry.index]
			run.Text = newTextAt[i]
			newRuns = append(newRuns, run)
			newOrder = append(newOrder, paragraphOrderEntry{kind: paragraphOrderRun, index: len(newRuns) - 1})
		case paragraphOrderBr:
			newBrs = append(newBrs, p.Breaks[entry.index])
			newOrder = append(newOrder, paragraphOrderEntry{kind: paragraphOrderBr, index: len(newBrs) - 1})
		case paragraphOrderField:
			newFlds = append(newFlds, p.Field[entry.index])
			newOrder = append(newOrder, paragraphOrderEntry{kind: paragraphOrderField, index: len(newFlds) - 1})
		}
	}

	p.Runs = newRuns
	p.Breaks = newBrs
	p.Field = newFlds
	p.paragraphOrder = newOrder

	return len(occurrences)
}
