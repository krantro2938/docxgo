package docx

import (
	"archive/zip"
	"bytes"
	"io"
	"testing"
)

// buildMinimalDocx constructs a tiny but valid .docx archive in memory.
//
// The document contains:
//   - Paragraph 1: w:paraId="AABBCCDD", style Heading1
//   - Paragraph 2: no paraId, no explicit style
//
// styles.xml includes <w:docDefaults> with Calibri 12 pt and a Heading1 style.
func buildMinimalDocx(t *testing.T) []byte {
	t.Helper()
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)

	addFile := func(name, content string) {
		t.Helper()
		f, err := zw.Create(name)
		if err != nil {
			t.Fatalf("create %s: %v", name, err)
		}
		if _, err := f.Write([]byte(content)); err != nil {
			t.Fatalf("write %s: %v", name, err)
		}
	}

	addFile("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`)

	addFile("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`)

	addFile("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`)

	addFile("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p w:paraId="AABBCCDD">
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Heading paragraph</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Normal paragraph</w:t></w:r>
    </w:p>
    <w:sectPr/>
  </w:body>
</w:document>`)

	addFile("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
        <w:sz w:val="24"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="160" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
</w:styles>`)

	if err := zw.Close(); err != nil {
		t.Fatalf("close zip: %v", err)
	}
	return buf.Bytes()
}

func TestGetParaId(t *testing.T) {
	doc, err := OpenDocumentFromBytes(buildMinimalDocx(t))
	if err != nil {
		t.Fatalf("OpenDocumentFromBytes: %v", err)
	}

	paras := doc.Paragraphs()
	if len(paras) < 2 {
		t.Fatalf("expected >= 2 paragraphs, got %d", len(paras))
	}

	// First paragraph has w:paraId="AABBCCDD"
	if got := paras[0].GetParaId(); got != "AABBCCDD" {
		t.Errorf("GetParaId (with paraId): got %q, want %q", got, "AABBCCDD")
	}

	// Second paragraph has no w:paraId in the XML, but gets an auto-generated one on creation.
	if got := paras[1].GetParaId(); got == "" {
		t.Errorf("GetParaId (no paraId in XML): expected auto-generated id, got empty string")
	}
}

func TestGetStyleID(t *testing.T) {
	doc, err := OpenDocumentFromBytes(buildMinimalDocx(t))
	if err != nil {
		t.Fatalf("OpenDocumentFromBytes: %v", err)
	}

	paras := doc.Paragraphs()
	if len(paras) < 2 {
		t.Fatalf("expected >= 2 paragraphs, got %d", len(paras))
	}

	// First paragraph has pStyle="Heading1"
	if got := paras[0].GetStyleID(); got != "Heading1" {
		t.Errorf("GetStyleID (styled): got %q, want %q", got, "Heading1")
	}

	// Second paragraph has no explicit style
	if got := paras[1].GetStyleID(); got != "" {
		t.Errorf("GetStyleID (unstyled): got %q, want empty string", got)
	}
}

func TestGetDocumentDefaults(t *testing.T) {
	doc, err := OpenDocumentFromBytes(buildMinimalDocx(t))
	if err != nil {
		t.Fatalf("OpenDocumentFromBytes: %v", err)
	}

	defaults, err := GetDocumentDefaults(doc)
	if err != nil {
		t.Fatalf("GetDocumentDefaults: %v", err)
	}

	// Font — raw half-points; w:sz val="24" → FontSize=24 (= 12 pt)
	if defaults.FontASCII != "Calibri" {
		t.Errorf("FontASCII: got %q, want %q", defaults.FontASCII, "Calibri")
	}
	if defaults.FontHAnsi != "Calibri" {
		t.Errorf("FontHAnsi: got %q, want %q", defaults.FontHAnsi, "Calibri")
	}
	if defaults.FontSize != 24 {
		t.Errorf("FontSize: got %d, want 24 (= 12 pt in half-points)", defaults.FontSize)
	}
	// Spacing — raw twips; w:after="160" → SpacingAfter=160 (= 8 pt)
	if defaults.SpacingAfter != 160 {
		t.Errorf("SpacingAfter: got %d, want 160 twips", defaults.SpacingAfter)
	}
	// Line spacing — raw OOXML value; w:line="276" → LineSpacing=276 (≈ 1.15×)
	if defaults.LineSpacing != 276 {
		t.Errorf("LineSpacing: got %d, want 276", defaults.LineSpacing)
	}
}

func TestGetDocumentDefaults_NewDocument(t *testing.T) {
	doc := NewDocument()
	defaults, err := GetDocumentDefaults(doc)
	if err != nil {
		t.Fatalf("GetDocumentDefaults on new document: %v", err)
	}
	// New documents have no preserved styles, so all fields should be zero.
	if defaults != (DocDefaults{}) {
		t.Errorf("expected zero DocDefaults for new document, got %+v", defaults)
	}
}

func TestAddStyle(t *testing.T) {
	doc, err := OpenDocumentFromBytes(buildMinimalDocx(t))
	if err != nil {
		t.Fatalf("OpenDocumentFromBytes: %v", err)
	}

	def := StyleDefinition{
		ID:             "TestCustomStyle",
		Name:           "Test Custom Style",
		BasedOn:        "Normal",
		FontFamily:     "Arial",
		FontSizePt:     14,
		Bold:           true,
		SpacingAfterPt: 12,
		LineSpacing:    1.5,
	}

	if err := AddStyle(doc, def); err != nil {
		t.Fatalf("AddStyle: %v", err)
	}

	// Adding the same style ID a second time must fail.
	if err := AddStyle(doc, def); err == nil {
		t.Error("expected error when adding duplicate style ID")
	}

	// Save to bytes, inspect the written styles.xml directly.
	var buf bytes.Buffer
	if _, err := doc.WriteTo(&buf); err != nil {
		t.Fatalf("WriteTo: %v", err)
	}

	stylesXML := readStylesFromZip(t, buf.Bytes())
	if !bytes.Contains(stylesXML, []byte("TestCustomStyle")) {
		t.Errorf("styles.xml does not contain TestCustomStyle after write:\n%s", stylesXML)
	}

	// Reopen the document and verify the style is still present (round-trip).
	doc2, err := OpenDocumentFromBytes(buf.Bytes())
	if err != nil {
		t.Fatalf("reopen: %v", err)
	}
	// Adding the same ID to the reopened document should fail — it exists.
	if err := AddStyle(doc2, def); err == nil {
		t.Error("expected error: style should still exist after round-trip reopen")
	}
}

func TestAddStyle_EmptyID(t *testing.T) {
	doc := NewDocument()
	if err := AddStyle(doc, StyleDefinition{ID: ""}); err == nil {
		t.Error("expected error for empty style ID")
	}
}

// readStylesFromZip opens a DOCX ZIP and returns the bytes of word/styles.xml.
func readStylesFromZip(t *testing.T, data []byte) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatalf("open zip: %v", err)
	}
	for _, f := range zr.File {
		if f.Name == "word/styles.xml" {
			rc, err := f.Open()
			if err != nil {
				t.Fatalf("open styles.xml: %v", err)
			}
			b, err := io.ReadAll(rc)
			rc.Close()
			if err != nil {
				t.Fatalf("read styles.xml: %v", err)
			}
			return b
		}
	}
	t.Fatal("word/styles.xml not found in DOCX archive")
	return nil
}
