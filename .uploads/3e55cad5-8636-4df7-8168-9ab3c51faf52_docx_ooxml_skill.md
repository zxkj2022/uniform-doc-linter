---
name: docx-ooxml-engine
description: OOXML (.docx) structural specification and lossless XML editing guide for building TypeScript/JavaScript Word document engines (such as docxEngine.ts). Use whenever parsing, modifying, merging tables, replacing placeholders, or repacking .docx ZIP/XML archives so Microsoft Word and WPS open generated files cleanly without repair dialogs.
---
# DOCX OOXML Engine Guide

Authoritative OOXML (ECMA-376) rules and defensive engineering patterns for writing `.docx` engines in TypeScript/JavaScript (`jszip`, `fast-xml-parser`, `@xmldom/xmldom`, etc.) without corrupting Word files.

## 1. OPC Package Structure (ZIP Archive)

A `.docx` file is an Open Packaging Conventions (OPC) ZIP archive. Never drop or rename core parts when repacking:

- `[Content_Types].xml`: Declares MIME types for every part (default extensions like `rels`/`xml`/`png` plus explicit `<Override>` entries for `/word/document.xml`, `/word/styles.xml`, `/word/numbering.xml`, etc.).
- `_rels/.rels`: Root relationships pointing to `word/document.xml`, `docProps/core.xml`, and `docProps/app.xml`.
- `word/document.xml`: Main body content (`<w:document><w:body>...</w:body></w:document>`).
- `word/_rels/document.xml.rels`: Maps `r:id` (for example `rId5`) to images (`media/image1.png`), headers, footers, hyperlinks, footnotes, and numbering.
- `word/styles.xml`, `word/numbering.xml`, `word/fontTable.xml`, `word/settings.xml`, `word/media/*`: Supporting parts that must remain intact during lossless editing.

### ZIP Repacking Rules

- Use forward slashes (`/`) for all ZIP entry paths and never prefix entries with `./` or `/`.
- Preserve untouched binary/XML entries byte-for-byte when modifying an existing `.docx`.
- Write XML files as UTF-8 without BOM, with `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.
- Never emit empty `.rels` stub files for unused parts, and ensure every `r:id` referenced in `document.xml` exists in `word/_rels/document.xml.rels`.

## 2. Namespaces (Never Strip or Rename Prefixes)

Preserve all `xmlns:*` declarations on `<w:document>` when serializing `word/document.xml`. Core prefixes Word expects:

- `w`: `http://schemas.openxmlformats.org/wordprocessingml/2006/main`
- `r`: `http://schemas.openxmlformats.org/officeDocument/2006/relationships`
- `wp`: `http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing`
- `a`: `http://schemas.openxmlformats.org/drawingml/2006/main`
- `pic`: `http://schemas.openxmlformats.org/drawingml/2006/picture`
- `mc`: `http://schemas.openxmlformats.org/markup-compatibility/2006`
- `w14`: `http://schemas.microsoft.com/office/word/2010/wordml`

Do not drop `mc:Ignorable` on `<w:document>` if `w14`/`w15` attributes remain in the document, or Word will flag unknown namespace attributes.

## 3. Text Runs, Fragmentation, and Lossless Editing

Word frequently splits a single logical phrase or template placeholder (such as `{{company_name}}`) across multiple `<w:r>` runs due to spellcheck (`<w:proofErr/>`), revision IDs (`w:rsidR`), or partial formatting.

- **Never do raw regex replacement on `document.xml` strings**: Replacing across XML tags breaks well-formedness and corrupts `<w:t>` boundaries.
- **Normalize at the paragraph (`<w:p>`) level**:
  1. Walk child `<w:r>` nodes of a `<w:p>` (also recurse into `<w:sdtContent>`, `<w:tc>`, `<w:txbxContent>`, headers, and footers).
  2. Ignore `<w:proofErr/>`, `<w:bookmarkStart/>`, `<w:bookmarkEnd/>`, and `<w:lastRenderedPageBreak/>` when scanning continuous text.
  3. Only merge adjacent `<w:r>` nodes if their `<w:rPr>` formatting is identical, or replace the matched span in the first `<w:t>` and clear the remaining spanned `<w:t>` nodes while keeping the first run's `<w:rPr>` intact.
- **Whitespace preservation**: Whenever a `<w:t>` starts or ends with a space (or contains consecutive spaces), you MUST set `xml:space="preserve"` on `<w:t>`.
- **Line breaks inside text**: Never put raw `\n` inside `<w:t>`. Split lines and insert `<w:br/>` elements between `<w:t>` siblings inside the same `<w:r>`, or create separate `<w:p>` elements.
- **Escape XML special characters and strip invalid control chars**: Escape `&`, `<`, `>` in text (`&amp;`, `&lt;`, `&gt;`), and strip illegal XML 1.0 control characters (`[\x00-\x08\x0B\x0C\x0E-\x1F]`) before serialization.

## 4. Tables, Merging, and Strict Child Ordering

Tables are the number-one cause of "Word found unreadable content" dialogs. Enforce every rule below:

- **Every `<w:tc>` MUST end with a block element (`<w:p>`)**: Even an empty or vertically-merged continuation cell must contain at least `<w:p/>`. An empty `<w:tc/>` or a `<w:tc>` ending directly in a nested `<w:tbl>` without a trailing `<w:p/>` will make Word refuse to open the file.
- **Dual widths in DXA (twips, 1440 DXA = 1 inch)**: Define `<w:tblGrid><w:gridCol w:w="..."/></w:tblGrid>` on the table AND `<w:tcW w:w="..." w:type="dxa"/>` inside every cell's `<w:tcPr>`. Avoid percentage widths when cross-compatibility with WPS and Google Docs matters.
- **Horizontal merge (`<w:gridSpan>`)**:
  - Put `<w:gridSpan w:val="N"/>` inside `<w:tcPr>` on the spanning cell.
  - Remove the `N - 1` absorbed `<w:tc>` siblings in that row.
  - Sum of `gridSpan` values across every `<w:tr>` must equal the number of `<w:gridCol>` entries in `<w:tblGrid>` (accounting for any `<w:gridBefore>` / `<w:gridAfter>`).
- **Vertical merge (`<w:vMerge>`)**:
  - Top cell of the merged range: `<w:vMerge w:val="restart"/>` inside `<w:tcPr>`.
  - Every continued cell below it in the same column: `<w:vMerge/>` (empty self-closing tag, or `w:val="continue"`) inside `<w:tcPr>`, and keep `<w:p/>` inside the `<w:tc>` (do NOT delete the cell).
  - If a merged block spans both horizontally and vertically, every continued row must also include the matching `<w:gridSpan w:val="N"/>` on its continued `<w:tc>`.
- **Strict XSD child element order** (Word validates schema order strictly):
  - Inside `<w:tbl>`: `<w:tblPr>` -> `<w:tblGrid>` -> `<w:tr>*`.
  - Inside `<w:tblPr>`: `tblStyle` -> `tblpPr` -> `tblOverlap` -> `bidiVisual` -> `tblStyleRowBandSize` -> `tblStyleColBandSize` -> `tblW` -> `jc` -> `tblCellSpacing` -> `tblInd` -> `tblBorders` -> `shd` -> `tblLayout` -> `tblCellMar` -> `tblLook`.
  - Inside `<w:tcPr>`: `cnfStyle` -> `tcW` -> `gridSpan` -> `hMerge` -> `vMerge` -> `tcBorders` -> `shd` -> `noWrap` -> `tcMar` -> `textDirection` -> `tcFitText` -> `vAlign`.
  - Inside `<w:pPr>`: `pStyle` -> `keepNext` -> `keepLines` -> `pageBreakBefore` -> `numPr` -> `pBdr` -> `shd` -> `tabs` -> `spacing` -> `ind` -> `jc` -> `rPr` -> `sectPr`.
  - Inside `<w:rPr>`: `rStyle` -> `rFonts` -> `b` -> `bCs` -> `i` -> `iCs` -> `caps` -> `smallCaps` -> `strike` -> `color` -> `spacing` -> `sz` -> `szCs` -> `highlight` -> `u` -> `shd` -> `vertAlign`.

## 5. High-Frequency Corruption Pitfalls

- **`<w:sectPr>` placement**: The final `<w:sectPr>` must be the last direct child of `<w:body>`. Inserting paragraphs or tables *after* `<w:sectPr>` breaks pagination or triggers repair dialogs.
- **Duplicate IDs**: Bookmark IDs (`w:id` on `<w:bookmarkStart>`/`<w:bookmarkEnd>`), drawing docPr IDs (`<wp:docPr id="...">`), and relationship IDs (`rId*`) must be unique within their scope. Always compute `maxExistingId + 1` when inserting new images, comments, or bookmarks.
- **Image insertion checklist**: Inserting an image requires updating 3 places atomically: (1) add binary under `word/media/imageN.ext`, (2) register extension in `[Content_Types].xml` if missing, (3) add `<Relationship>` in `word/_rels/document.xml.rels` and reference its `rId` in `<a:blip r:embed="rIdN"/>` with positive EMU dimensions (`1 px = 9525 EMU` at 96 DPI).
- **Serializer safety**: Prefer DOM-based XML parsers (`@xmldom/xmldom`) over object-to-XML serializers (`fast-xml-parser` default object mode) when editing existing `document.xml`, because object mode often reorders mixed sibling elements (like `<w:p>` and `<w:tbl>`, or `<w:t>` and `<w:br/>`) and destroys document structure.

## 6. Verification Checklist for `docxEngine.ts`

Before finishing any `.docx` engine change, verify with automated tests:

1. Re-open the output buffer with `jszip` and parse every `.xml` and `.rels` entry with a strict XML parser (zero syntax errors).
2. Assert every `<w:tc>` has at least one `<w:p>` child and ends with `<w:p>`.
3. Assert every `<w:tr>` column count (summing `gridSpan`) matches `<w:tblGrid>` `<w:gridCol>` count.
4. Assert every `r:id` / `r:embed` in `word/document.xml` resolves to an existing target in `word/_rels/document.xml.rels` and inside the ZIP.
5. Open the generated `.docx` in Microsoft Word or LibreOffice (`soffice --headless --convert-to pdf`) to confirm zero repair warnings and intact layout.
