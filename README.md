# TSOOXML DOCX

This repository is a focused TypeScript `.docx` generator.

It intentionally starts with only the parts of ECMA-376 that matter for Word documents:

- Open Packaging Conventions from Part 2
- WordprocessingML from Part 1
- Minimal document properties and relationships

It does not try to cover SpreadsheetML, PresentationML, VML, or transitional migration features in the first iteration.

## Current capabilities

- document metadata
- paragraphs and headings
- title and subtitle styles
- bold, italic, underline, strike, subscript, superscript
- font family, size, color, and highlight
- left, center, right, and justified alignment
- paragraph spacing and indents
- bullet and numbered lists
- tables
- page breaks
- bookmarks
- hyperlinks
- right-to-left paragraph and run markup
- header and footer parts
- page number and total pages fields
- table of contents field
- list of figures, list of tables, and list of appendices fields (`tableOfFigures`, `tableOfTables`, `tableOfAppendices`)
- page margins and orientation

See [docs/feature-matrix.md](docs/feature-matrix.md) for a Word-tab-oriented support matrix.

## Why this scope

Reading the ECMA archive shows that generating a practical `.docx` does not require the full standard surface. The small interoperable core is:

- `[Content_Types].xml`
- `_rels/.rels`
- `docProps/core.xml`
- `docProps/app.xml`
- `word/document.xml`
- `word/styles.xml`
- `word/_rels/document.xml.rels`

That is the slice this repo implements first.

## Install

```bash
npm install
```

## Build

```bash
npm run build
```

## Example

```bash
npm run example
```

This writes `output/basic.docx`.

## Showcase

```bash
npm run showcase
```

This writes `output/showcase.docx` and exercises the richer feature set.

## Test

```bash
npm test
```

The test generates a document, unzips it, and verifies the required package parts and key XML content.
