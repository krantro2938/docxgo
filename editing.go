/*
MIT License

Copyright (c) 2025 Misael Monterroca

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
*/

package docx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"strconv"

	"github.com/mmonterroca/docxgo/v2/domain"
	xmlstructs "github.com/mmonterroca/docxgo/v2/internal/xml"
)

// DocDefaults holds the document-wide base formatting defaults read from
// word/styles.xml (<w:docDefaults>). Fields are zero/empty/false when absent.
//
// Integer units match the rest of the library:
//   - font size in half-points (24 = 12 pt) — same as Run.SetSize
//   - spacing/indent in twips (160 = 8 pt) — same as Paragraph.SetSpacingAfter / SetIndent
//   - line spacing as raw OOXML line value (240 = single) — same as LineSpacing.Value
type DocDefaults struct {
	// Run property defaults (w:rPrDefault/w:rPr)
	FontASCII    string // w:rFonts @w:ascii
	FontHAnsi    string // w:rFonts @w:hAnsi
	FontEastAsia string // w:rFonts @w:eastAsia
	FontCS       string // w:rFonts @w:cs
	FontSize     int    // w:sz   @w:val  (half-points; 24 = 12 pt)
	FontSizeCS   int    // w:szCs @w:val  (half-points)
	Bold         bool   // w:b is present and not explicitly disabled
	Italic       bool   // w:i is present and not explicitly disabled
	Strike       bool   // w:strike is present and not explicitly disabled
	Color        string // w:color @w:val (hex string, e.g. "FF0000"; "auto" → "")
	Language     string // w:lang @w:val  (e.g. "en-US")

	// Paragraph property defaults (w:pPrDefault/w:pPr)
	SpacingBefore   int // w:spacing @w:before   (twips)
	SpacingAfter    int // w:spacing @w:after    (twips)
	LineSpacing     int // w:spacing @w:line     (raw; 240 = single)
	IndentLeft      int // w:ind @w:left         (twips)
	IndentRight     int // w:ind @w:right        (twips)
	IndentFirstLine int // w:ind @w:firstLine    (twips)
	IndentHanging   int // w:ind @w:hanging      (twips)
}

// StyleDefinition describes a new paragraph style to add to the document.
// Only non-zero / non-empty fields are written into the XML.
type StyleDefinition struct {
	ID             string  // w:styleId attribute (required)
	Name           string  // <w:name w:val="..."/>
	BasedOn        string  // <w:basedOn w:val="..."/> — empty means no inheritance
	FontFamily     string
	FontSizePt     float64
	Bold           bool
	Italic         bool
	SpacingAfterPt float64 // stored as w:spacing w:after = val * 20
	LineSpacing    float64 // stored as w:spacing w:line = val * 240
}

// GetDocumentDefaults reads document-wide formatting defaults from the
// document's styles.xml (<w:docDefaults>). Returns zero DocDefaults without
// error for newly-created documents that have no preserved styles.xml.
func GetDocumentDefaults(doc domain.Document) (DocDefaults, error) {
	data := preservedStylesOf(doc)
	if len(data) == 0 {
		return DocDefaults{}, nil
	}
	return parseDocDefaults(data)
}

// AddStyle adds a new <w:style w:type="paragraph"> entry to the document's
// styles.xml. Returns an error if a style with the same ID already exists.
// For documents that have no preserved styles.xml (newly created), a minimal
// bootstrap styles.xml is used as the base.
func AddStyle(doc domain.Document, def StyleDefinition) error {
	if def.ID == "" {
		return fmt.Errorf("AddStyle: style ID cannot be empty")
	}

	data := preservedStylesOf(doc)
	if len(data) == 0 {
		data = []byte(minimalStylesXML)
	}

	if styleIDExists(data, def.ID) {
		return fmt.Errorf("AddStyle: style %q already exists", def.ID)
	}

	fragment, err := marshalStyleXML(def)
	if err != nil {
		return fmt.Errorf("AddStyle: %w", err)
	}

	updated, err := injectStyleXML(data, fragment)
	if err != nil {
		return fmt.Errorf("AddStyle: %w", err)
	}

	if setter, ok := doc.(interface{ SetPreservedStylesPart([]byte) }); ok {
		setter.SetPreservedStylesPart(updated)
	}
	return nil
}

// ── internal helpers ──────────────────────────────────────────────────────────

// minimalStylesXML is used as a bootstrap base when AddStyle is called on a
// document that has no preserved styles.xml yet.
const minimalStylesXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
	`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
	`<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
	`<w:name w:val="Normal"/></w:style>` +
	`</w:styles>`

// preservedStylesOf retrieves the stored styles.xml bytes from doc via the
// concrete PreservedStylesPartInfo method (accessed through a local interface
// to avoid coupling to the internal/core package).
func preservedStylesOf(doc domain.Document) []byte {
	type reader interface{ PreservedStylesPartInfo() []byte }
	if r, ok := doc.(reader); ok {
		return r.PreservedStylesPartInfo()
	}
	return nil
}

// parseDocDefaults token-scans data for <w:docDefaults> and returns the values
// found. Returns a partial result on malformed XML rather than an error.
func parseDocDefaults(data []byte) (DocDefaults, error) {
	var result DocDefaults
	dec := xml.NewDecoder(bytes.NewReader(data))
	dec.Strict = false

	var stack []string

	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return result, nil // tolerate malformed XML; return what we have
		}

		switch t := tok.(type) {
		case xml.StartElement:
			stack = append(stack, t.Name.Local)
			n := len(stack)

			// All run-property elements live inside docDefaults/rPrDefault/rPr.
			inRPr := n >= 4 &&
				stack[n-2] == "rPr" && stack[n-3] == "rPrDefault" && stack[n-4] == "docDefaults"

			// All paragraph-property elements live inside docDefaults/pPrDefault/pPr.
			inPPr := n >= 4 &&
				stack[n-2] == "pPr" && stack[n-3] == "pPrDefault" && stack[n-4] == "docDefaults"

			local := stack[n-1]

			switch {
			// ── run property elements ─────────────────────────────────────────

			case inRPr && local == "rFonts":
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "ascii":
						result.FontASCII = a.Value
					case "hAnsi":
						result.FontHAnsi = a.Value
					case "eastAsia":
						result.FontEastAsia = a.Value
					case "cs":
						result.FontCS = a.Value
					}
				}

			case inRPr && local == "sz":
				for _, a := range t.Attr {
					if a.Name.Local == "val" {
						if v, e := strconv.Atoi(a.Value); e == nil && v > 0 {
							result.FontSize = v
						}
					}
				}

			case inRPr && local == "szCs":
				for _, a := range t.Attr {
					if a.Name.Local == "val" {
						if v, e := strconv.Atoi(a.Value); e == nil && v > 0 {
							result.FontSizeCS = v
						}
					}
				}

			case inRPr && local == "b":
				result.Bold = onOffAttr(t.Attr)

			case inRPr && local == "i":
				result.Italic = onOffAttr(t.Attr)

			case inRPr && local == "strike":
				result.Strike = onOffAttr(t.Attr)

			case inRPr && local == "color":
				for _, a := range t.Attr {
					if a.Name.Local == "val" && a.Value != "auto" {
						result.Color = a.Value
					}
				}

			case inRPr && local == "lang":
				for _, a := range t.Attr {
					if a.Name.Local == "val" {
						result.Language = a.Value
					}
				}

			// ── paragraph property elements ───────────────────────────────────

			case inPPr && local == "spacing":
				for _, a := range t.Attr {
					v, e := strconv.Atoi(a.Value)
					if e != nil || v < 0 {
						continue
					}
					switch a.Name.Local {
					case "before":
						result.SpacingBefore = v
					case "after":
						result.SpacingAfter = v
					case "line":
						result.LineSpacing = v
					}
				}

			case inPPr && local == "ind":
				for _, a := range t.Attr {
					v, e := strconv.Atoi(a.Value)
					if e != nil {
						continue
					}
					switch a.Name.Local {
					case "left":
						result.IndentLeft = v
					case "right":
						result.IndentRight = v
					case "firstLine":
						result.IndentFirstLine = v
					case "hanging":
						result.IndentHanging = v
					}
				}
			}

		case xml.EndElement:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		}
	}
	return result, nil
}

// onOffAttr interprets an OOXML on/off element's w:val attribute.
// Absence of the attribute, or values "1"/"true"/"on", mean true.
// "0"/"false"/"off" means false.
func onOffAttr(attrs []xml.Attr) bool {
	for _, a := range attrs {
		if a.Name.Local == "val" {
			switch a.Value {
			case "0", "false", "off":
				return false
			}
			return true
		}
	}
	return true // element present without w:val → enabled
}

// styleIDExists reports whether a style with the given ID already exists in
// the provided styles.xml bytes.
func styleIDExists(data []byte, id string) bool {
	dec := xml.NewDecoder(bytes.NewReader(data))
	for {
		tok, err := dec.Token()
		if err != nil {
			return false
		}
		if start, ok := tok.(xml.StartElement); ok && start.Name.Local == "style" {
			for _, a := range start.Attr {
				if a.Name.Local == "styleId" && a.Value == id {
					return true
				}
			}
		}
	}
}

// marshalStyleXML builds the XML fragment for a new paragraph style using the
// existing internal XML structs (which are designed for marshaling).
func marshalStyleXML(def StyleDefinition) ([]byte, error) {
	style := &xmlstructs.Style{
		Type:    "paragraph",
		StyleID: def.ID,
		Name:    &xmlstructs.StyleName{Val: def.Name},
	}
	if def.BasedOn != "" {
		style.BasedOn = &xmlstructs.BasedOn{Val: def.BasedOn}
	}

	if def.SpacingAfterPt > 0 || def.LineSpacing > 0 {
		sp := &xmlstructs.StyleSpacing{}
		if def.SpacingAfterPt > 0 {
			v := int(def.SpacingAfterPt * 20)
			sp.After = &v
		}
		if def.LineSpacing > 0 {
			v := int(def.LineSpacing * 240)
			sp.Line = &v
			sp.LineRule = "auto"
		}
		style.ParaProps = &xmlstructs.StyleParagraphProperties{Spacing: sp}
	}

	var runPr *xmlstructs.RunProperties
	ensureRunPr := func() *xmlstructs.RunProperties {
		if runPr == nil {
			runPr = &xmlstructs.RunProperties{}
		}
		return runPr
	}
	if def.FontFamily != "" {
		ensureRunPr().Font = &xmlstructs.Font{ASCII: def.FontFamily, HAnsi: def.FontFamily}
	}
	if def.FontSizePt > 0 {
		v := int(def.FontSizePt * 2)
		ensureRunPr().Size = &xmlstructs.HalfPt{Val: v}
		ensureRunPr().SizeCS = &xmlstructs.HalfPt{Val: v}
	}
	if def.Bold {
		ensureRunPr().Bold = &xmlstructs.BoolValue{}
	}
	if def.Italic {
		ensureRunPr().Italic = &xmlstructs.BoolValue{}
	}
	style.RunProps = runPr

	return xml.Marshal(style)
}

// injectStyleXML inserts styleXML into stylesData immediately before the
// closing </w:styles> tag.
func injectStyleXML(stylesData, styleXML []byte) ([]byte, error) {
	closing := []byte("</w:styles>")
	idx := bytes.LastIndex(stylesData, closing)
	if idx < 0 {
		return nil, fmt.Errorf("malformed styles.xml: missing </w:styles>")
	}
	result := make([]byte, 0, len(stylesData)+len(styleXML)+1)
	result = append(result, stylesData[:idx]...)
	result = append(result, styleXML...)
	result = append(result, closing...)
	return result, nil
}
