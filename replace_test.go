package gopptx

import (
	"path/filepath"
	"testing"
)

// TestReplaceSlideText checks that ReplaceSlideText replaces the occurrences of the
// old text in the text runs of the shapes of the slide: the occurrence in a
// single run, the occurrence that spans the runs (the placeholder split
// between the runs, the runs of the occurrence are merged into a single run
// with the run properties of the first run of the occurrence), the multiple
// and the adjacent occurrences in a single run, and the occurrence that
// crosses a line break or a field of the paragraph is not replaced. The
// paragraph properties of the paragraph are kept, and the replacement is
// preserved on save and on the next load.
func TestReplaceSlideText(t *testing.T) {
	f := NewFile()
	defer f.Close()
	slideID := f.GetSlideList()[0]
	titleID := titleShapeID(t, f, slideID)

	if n, err := f.ReplaceSlideText(999, "a", "b"); err == nil || n != 0 {
		t.Fatalf("expected an error for the non existing slide: n=%d err=%v", n, err)
	}
	if n, err := f.ReplaceSlideText(slideID, "", "b"); err != nil || n != 0 {
		t.Fatalf("the empty old text: n=%d err=%v", n, err)
	}

	bold := 1
	setParagraphs := func(paragraphs [][]TextRun) {
		t.Helper()
		if err := f.SetShapeTextRuns(slideID, titleID, paragraphs); err != nil {
			t.Fatal(err)
		}
	}
	getRuns := func() [][]TextRun {
		t.Helper()
		runs, err := f.GetShapeTextRuns(slideID, titleID)
		if err != nil {
			t.Fatal(err)
		}
		return runs
	}

	// the occurrence in a single run
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "Hello {{name}}"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "{{name}}", "World"); err != nil || n != 1 {
		t.Fatalf("the single run replacement: n=%d err=%v", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "Hello World" {
		t.Fatalf("the single run replacement = %q (err=%v), want %q", text, err, "Hello World")
	}

	// the occurrence that spans the runs: the runs of the occurrence are
	// merged into a single run with the run properties of the first run of
	// the occurrence (the bold), the middle runs are dropped
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "Pre"}},
		{Kind: TextRunText, Run: DecodeRuns{RunProperties: &DecodeRunProperties{Bold: &bold}, Text: "{{"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "name"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "}}"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "Post"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "{{name}}", "NEW"); err != nil || n != 1 {
		t.Fatalf("the cross-run replacement: n=%d err=%v", n, err)
	}
	runs := getRuns()
	if len(runs) != 1 || len(runs[0]) != 3 {
		t.Fatalf("the number of the runs after the cross-run replacement = %d: %+v", len(runs[0]), runs[0])
	}
	if runs[0][0].Run.Text != "Pre" || runs[0][1].Run.Text != "NEW" || runs[0][2].Run.Text != "Post" {
		t.Fatalf("the runs after the cross-run replacement are not merged: %+v", runs[0])
	}
	if runs[0][1].Run.RunProperties == nil ||
		runs[0][1].Run.RunProperties.Bold == nil || *runs[0][1].Run.RunProperties.Bold != 1 {
		t.Fatalf("the run properties of the first run of the occurrence are not kept: %+v", runs[0][1].Run.RunProperties)
	}

	// the multiple occurrences in a single run
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "A{{p}}B{{p}}C"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "{{p}}", "X"); err != nil || n != 2 {
		t.Fatalf("the multiple occurrences: n=%d err=%v", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "AXBXC" {
		t.Fatalf("the multiple occurrences = %q (err=%v), want %q", text, err, "AXBXC")
	}

	// the adjacent occurrences in a single run
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "{{p}}{{p}}"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "{{p}}", "X"); err != nil || n != 2 {
		t.Fatalf("the adjacent occurrences: n=%d err=%v", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "XX" {
		t.Fatalf("the adjacent occurrences = %q (err=%v), want %q", text, err, "XX")
	}

	// the occurrence that crosses the line break of the paragraph is not
	// replaced
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "A"}},
		{Kind: TextRunBreak, Break: DecodeBr{}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "B"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "AB", "C"); err != nil || n != 0 {
		t.Fatalf("the occurrence across the line break: n=%d err=%v", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "A\nB" {
		t.Fatalf("the text across the line break = %q (err=%v), want %q", text, err, "A\nB")
	}

	// the occurrence that crosses the field of the paragraph is not
	// replaced
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "A"}},
		{Kind: TextRunField, Field: DecodeField{ID: "{00000000-0000-0000-0000-000000000001}", Type: FieldSlideNumber, Text: "1"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "B"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "A1B", "C"); err != nil || n != 0 {
		t.Fatalf("the occurrence across the field: n=%d err=%v", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "A1B" {
		t.Fatalf("the text across the field = %q (err=%v), want %q", text, err, "A1B")
	}

	// the paragraph properties of the paragraph are kept by the replacement
	align := "l"
	if err := f.SetShapeTextParagraphs(slideID, titleID, []TextParagraph{
		{
			Properties: &DecodeParagraphProperties{Align: &align},
			Runs: []TextRun{
				{Kind: TextRunText, Run: DecodeRuns{Text: "x {{t}} y"}},
			},
		},
	}); err != nil {
		t.Fatal(err)
	}
	if n, err := f.ReplaceSlideText(slideID, "{{t}}", "T"); err != nil || n != 1 {
		t.Fatalf("the replacement with the paragraph properties: n=%d err=%v", n, err)
	}
	paras, err := f.GetShapeTextParagraphs(slideID, titleID)
	if err != nil {
		t.Fatal(err)
	}
	if paras[0].Properties == nil || paras[0].Properties.Align == nil || *paras[0].Properties.Align != "l" {
		t.Fatalf("the paragraph properties are lost by the replacement: %+v", paras[0].Properties)
	}

	// the replacement is preserved on save and on the next load
	setParagraphs([][]TextRun{{
		{Kind: TextRunText, Run: DecodeRuns{Text: "Pre {{"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "name"}},
		{Kind: TextRunText, Run: DecodeRuns{Text: "}} Post"}},
	}})
	if n, err := f.ReplaceSlideText(slideID, "{{name}}", "NEW"); err != nil || n != 1 {
		t.Fatalf("the cross-run replacement before save: n=%d err=%v", n, err)
	}
	out := filepath.Join(t.TempDir(), "replace.pptx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	f2, err := OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f2.Close()
	if text, err := f2.GetShapeText(slideID, titleID); err != nil || text != "Pre NEW Post" {
		t.Fatalf("the replacement after load = %q (err=%v), want %q", text, err, "Pre NEW Post")
	}
}

// TestReplaceText checks that ReplaceText replaces the occurrences of the
// old text in the text runs of the shapes of all the slides of the
// presentation and returns the total count of the replaced occurrences.
func TestReplaceText(t *testing.T) {
	f := NewFile()
	defer f.Close()
	slideID := f.GetSlideList()[0]
	titleID := titleShapeID(t, f, slideID)

	if err := f.SetShapeText(slideID, titleID, "{{p}}"); err != nil {
		t.Fatal(err)
	}
	slide2, err := f.NewSlide()
	if err != nil {
		t.Fatal(err)
	}
	shapeID, err := f.CreateShape(slide2, DecodeShapeProperties{}, DecodeTextBody{
		BodyProperties: &DecodeBodyProperties{},
		Paragraph:      []DecodeParagraph{{Runs: []DecodeRuns{{Text: "{{p}}"}}}},
	})
	if err != nil {
		t.Fatal(err)
	}

	if n, err := f.ReplaceText("{{p}}", "Q"); err != nil || n != 2 {
		t.Fatalf("ReplaceText: n=%d err=%v, want n=2", n, err)
	}
	if text, err := f.GetShapeText(slideID, titleID); err != nil || text != "Q" {
		t.Fatalf("the text of the first slide = %q (err=%v), want %q", text, err, "Q")
	}
	if text, err := f.GetShapeText(slide2, shapeID); err != nil || text != "Q" {
		t.Fatalf("the text of the second slide = %q (err=%v), want %q", text, err, "Q")
	}

	if n, err := f.ReplaceText("{{p}}", "Q"); err != nil || n != 0 {
		t.Fatalf("the second ReplaceText: n=%d err=%v, want n=0", n, err)
	}
}
