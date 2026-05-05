# Feature Matrix

This matrix maps the requested Microsoft Word ribbon commands to the current scope of this generator.

Status meanings:

- `Implemented`: available in the generator now
- `Composable`: not a dedicated API yet, but achievable by combining current primitives
- `Planned`: fits the generator and should be implemented later
- `Out of scope`: editor or application behavior rather than document-generation output

## 1. Home

### Clipboard

| Feature | Status | Notes |
| --- | --- | --- |
| Paste | Out of scope | Editor behavior |
| Cut | Out of scope | Editor behavior |
| Copy | Out of scope | Editor behavior |
| Format Painter | Out of scope | Editor behavior |

### Font

| Feature | Status | Notes |
| --- | --- | --- |
| Font name | Implemented | `fontName` on text runs |
| Font size | Implemented | `fontSize` on text runs |
| Grow Font | Composable | Increase `fontSize` in your input model |
| Shrink Font | Composable | Decrease `fontSize` in your input model |
| Change Case | Composable | Transform source text before generation |
| Clear All Formatting | Composable | Omit run and paragraph styling |
| Bold | Implemented | `bold` on text runs |
| Italic | Implemented | `italic` on text runs |
| Underline | Implemented | `underline` on text runs |
| Strikethrough | Implemented | `strike` on text runs |
| Subscript | Implemented | `subscript` on text runs |
| Superscript | Implemented | `superscript` on text runs |
| Text Effects | Planned | OOXML supports this but the repo does not yet expose it |
| Text Highlight Color | Implemented | `highlight` on text runs |
| Font Color | Implemented | `color` on text runs |

### Paragraph

| Feature | Status | Notes |
| --- | --- | --- |
| Bullets | Implemented | `bulletItem()` or paragraph `list` |
| Numbering | Implemented | `numberedItem()` or paragraph `list` |
| Multilevel List | Implemented | paragraph `list.level` |
| Decrease Indent | Composable | Adjust `indentLeft` |
| Increase Indent | Composable | Adjust `indentLeft` |
| Sort | Out of scope | Application behavior |
| Show/Hide Paragraph Marks | Out of scope | Viewer/editor behavior |
| Align Left | Implemented | paragraph `alignment` |
| Center | Implemented | paragraph `alignment` |
| Align Right | Implemented | paragraph `alignment` |
| Justify | Implemented | paragraph `alignment` |
| Line and Paragraph Spacing | Implemented | `lineSpacing`, `spacingBefore`, `spacingAfter` |
| Shading | Planned | table-cell shading exists; paragraph shading not exposed yet |
| Borders | Planned | table borders exist; paragraph borders not exposed yet |

### Styles

| Feature | Status | Notes |
| --- | --- | --- |
| Normal | Implemented | built-in style |
| No Spacing | Implemented | built-in style |
| Heading 1 | Implemented | built-in style |
| Heading 2 | Implemented | built-in style |
| Title | Implemented | built-in style |
| Subtitle | Implemented | built-in style |
| Emphasis | Implemented | character style |
| Strong | Implemented | character style |
| Styles Pane | Out of scope | Word UI |

### Editing

| Feature | Status | Notes |
| --- | --- | --- |
| Find | Out of scope | Editor behavior |
| Replace | Out of scope | Editor behavior |
| Select | Out of scope | Editor behavior |

## 2. Insert

### Pages

| Feature | Status | Notes |
| --- | --- | --- |
| Cover Page | Planned | Can be composed manually today with title/subtitle and layout |
| Blank Page | Composable | Use a page break plus empty content |
| Page Break | Implemented | `pageBreak()` |

### Tables

| Feature | Status | Notes |
| --- | --- | --- |
| Table | Implemented | `table()`, `row()`, `cell()` |
| Draw Table | Out of scope | Word UI |
| Excel Spreadsheet | Planned | Embed package/object support not implemented |
| Quick Tables | Planned | Could be exposed as presets |

### Illustrations

| Feature | Status | Notes |
| --- | --- | --- |
| Pictures | Planned | media parts and drawing relationships needed |
| Online Pictures | Out of scope | Word service/UI behavior |
| Shapes | Planned | DrawingML support needed |
| Icons | Planned | media/vector embedding support needed |
| 3D Models | Planned | richer media/embedding support needed |
| SmartArt | Planned | complex DrawingML diagram support needed |
| Chart | Planned | chart parts and drawing relationships needed |
| Screenshot | Planned | treated like pictures once image support exists |

### Links

| Feature | Status | Notes |
| --- | --- | --- |
| Link / Hyperlink | Implemented | `hyperlink()` |
| Bookmark | Implemented | paragraph `bookmark` |
| Cross-reference | Planned | bookmark-backed field generation not exposed yet |

### Header & Footer

| Feature | Status | Notes |
| --- | --- | --- |
| Header | Implemented | document `header.blocks` |
| Footer | Implemented | document `footer.blocks` |
| Page Number | Implemented | `pageNumber()` and `totalPages()` fields |

### Text

| Feature | Status | Notes |
| --- | --- | --- |
| Text Box | Planned | requires drawing/textbox parts |
| Quick Parts | Planned | document-property and field helpers fit this repo |
| WordArt | Planned | DrawingML support needed |
| Drop Cap | Planned | paragraph/frame settings needed |
| Signature Line | Planned | specialized structured content not implemented |
| Date & Time | Composable | use `field()` or generate text before output |
| Object | Planned | embedded object packaging support needed |

### Symbols

| Feature | Status | Notes |
| --- | --- | --- |
| Equation | Planned | OMML generation not implemented |
| Symbol | Composable | emit Unicode characters directly |

### Media / Add-ins

| Feature | Status | Notes |
| --- | --- | --- |
| Online Video | Planned | embedded object/media support needed |
| Get Add-ins | Out of scope | Word UI/service behavior |
| My Add-ins | Out of scope | Word UI/service behavior |

## 3. Design

### Document Formatting

| Feature | Status | Notes |
| --- | --- | --- |
| Themes | Planned | theme part support not implemented |
| Colors | Planned | partial today through direct run styling |
| Fonts | Partial | direct font assignment exists; theme fonts do not |
| Paragraph Spacing | Implemented | paragraph style and direct spacing settings |
| Effects | Planned | theme/effects support needed |
| Set as Default | Out of scope | Word profile behavior |

### Page Background

| Feature | Status | Notes |
| --- | --- | --- |
| Watermark | Planned | can be implemented via header shapes or VML/DrawingML |
| Page Color | Planned | background settings not exposed |
| Page Borders | Planned | section/page border settings not exposed |

## 4. Layout

### Page Setup

| Feature | Status | Notes |
| --- | --- | --- |
| Margins | Implemented | document `layout.margins` |
| Orientation | Implemented | document `layout.orientation` |
| Size | Implemented | document `layout.pageSize` |
| Columns | Planned | section column settings not exposed |
| Breaks | Partial | page breaks implemented; section/column breaks not yet |
| Line Numbers | Planned | section settings not exposed |
| Hyphenation | Planned | document settings not exposed |

### Paragraph

| Feature | Status | Notes |
| --- | --- | --- |
| Indent Left | Implemented | `indentLeft` |
| Indent Right | Implemented | `indentRight` |
| Spacing Before | Implemented | `spacingBefore` |
| Spacing After | Implemented | `spacingAfter` |

### Arrange

| Feature | Status | Notes |
| --- | --- | --- |
| Position | Planned | drawing/anchoring support needed |
| Wrap Text | Planned | drawing/anchoring support needed |
| Bring Forward | Out of scope | editor/layering behavior |
| Send Backward | Out of scope | editor/layering behavior |
| Selection Pane | Out of scope | Word UI |
| Align | Planned | drawing alignment support needed |
| Group | Planned | grouped drawings/shapes support needed |
| Rotate | Planned | drawing transforms support needed |

## 5. References

### Table of Contents

| Feature | Status | Notes |
| --- | --- | --- |
| Table of Contents | Implemented | `toc()` inserts a TOC field |
| Add Text | Composable | use heading styles or your own styles |
| Update Table | Partial | field is emitted; Word updates it on open |

### Footnotes

| Feature | Status | Notes |
| --- | --- | --- |
| Insert Footnote | Planned | footnotes part not implemented |
| Insert Endnote | Planned | endnotes part not implemented |
| Next Footnote | Out of scope | Word UI |
| Show Notes | Out of scope | Word UI |

### Research / Citations

| Feature | Status | Notes |
| --- | --- | --- |
| Insert Citation | Planned | bibliography source parts not implemented |
| Manage Sources | Out of scope | Word UI/data management |
| Style | Planned | bibliography/citation styles not implemented |
| Bibliography | Planned | bibliography field and sources not implemented |

### Captions

| Feature | Status | Notes |
| --- | --- | --- |
| Insert Caption | Composable | combine `field(" SEQ <Label> \\* ARABIC ")` with surrounding text |
| Table of Figures | Implemented | `tableOfFigures()`, `tableOfTables()`, `tableOfAppendices()` emit `TOC \\c "<label>"` fields |
| Update Table | Partial | field-based, populated when Word updates fields |
| Cross-reference | Planned | bookmark/field helper not implemented |

### Index

| Feature | Status | Notes |
| --- | --- | --- |
| Mark Entry | Planned | index fields not implemented |
| Insert Index | Planned | index field support not implemented |

### Table of Authorities

| Feature | Status | Notes |
| --- | --- | --- |
| Mark Citation | Planned | not implemented |
| Insert Table of Authorities | Planned | not implemented |

## 6. Mailings

| Feature | Status | Notes |
| --- | --- | --- |
| Envelopes | Planned | document preset, not a dedicated API yet |
| Labels | Planned | table/layout preset, not a dedicated API yet |
| Start Mail Merge | Planned | data merge layer not implemented |
| Select Recipients | Out of scope | data source UI/workflow |
| Edit Recipient List | Out of scope | UI/workflow |
| Highlight Merge Fields | Out of scope | UI behavior |
| Address Block | Planned | merge field helper not implemented |
| Greeting Line | Planned | merge field helper not implemented |
| Insert Merge Field | Planned | merge field helper not implemented |
| Rules | Planned | merge logic layer not implemented |
| Match Fields | Planned | merge mapping layer not implemented |
| Update Labels | Planned | merge/layout helper not implemented |
| Preview Results | Out of scope | UI behavior |
| Find Recipient | Out of scope | UI behavior |
| Check for Errors | Planned | merge validation layer not implemented |
| Finish & Merge | Planned | final merge/export helper not implemented |

## 7. Review

| Feature | Status | Notes |
| --- | --- | --- |
| Editor / Spelling & Grammar | Out of scope | language tooling, not package generation |
| Thesaurus | Out of scope | language tooling |
| Word Count | Composable | can be computed before generation |
| Read Aloud | Out of scope | application behavior |
| Check Accessibility | Planned | validation helper could be added |
| Translate | Out of scope | language service behavior |
| Language | Planned | broader language metadata beyond defaults |
| New Comment | Planned | comments part not implemented |
| Delete | Out of scope | editor behavior |
| Previous | Out of scope | editor behavior |
| Next | Out of scope | editor behavior |
| Track Changes | Planned | revision markup not implemented |
| Show Markup | Out of scope | viewer/editor behavior |
| Reviewing Pane | Out of scope | Word UI |
| Accept | Out of scope | editor behavior |
| Reject | Out of scope | editor behavior |
| Compare | Planned | document diffing layer not implemented |
| Combine | Planned | merge/revision layer not implemented |
| Restrict Editing | Planned | document protection settings not implemented |

## 8. View

All items in the View tab are `Out of scope` for this repository because they are display behavior in Word rather than document-generation output.

Included commands:

- Read Mode
- Print Layout
- Web Layout
- Outline
- Draft
- Ruler
- Gridlines
- Navigation Pane
- Zoom
- 100%
- One Page
- Multiple Pages
- Page Width
- New Window
- Arrange All
- Split
- View Side by Side
- Synchronous Scrolling
- Switch Windows
- Macros

## 9. File

All listed File commands are `Out of scope` for the generator because they are application actions:

- New
- Open
- Info
- Save
- Save As
- Print
- Share
- Export
- Close
- Account
- Options

## 10. Draw

| Feature | Status | Notes |
| --- | --- | --- |
| Draw with Touch | Out of scope | input behavior |
| Pen | Planned | ink parts are not implemented |
| Pencil | Planned | ink parts are not implemented |
| Highlighter | Planned | ink parts are not implemented |
| Eraser | Out of scope | editing behavior |
| Ruler | Out of scope | Word UI |
| Ink to Shape | Out of scope | application behavior |
| Ink to Text | Out of scope | application behavior |

## 11. Developer

| Feature | Status | Notes |
| --- | --- | --- |
| Visual Basic | Out of scope | VBA project support not implemented |
| Macros | Out of scope | macro project parts not implemented |
| Record Macro | Out of scope | Word UI |
| Add-ins | Out of scope | Word host behavior |
| Content Controls | Planned | structured document tags fit the repo but are not implemented |
| Design Mode | Out of scope | Word UI |
| XML Mapping Pane | Planned | custom XML parts and mapping not implemented |
| Protect Document | Planned | protection settings not implemented |
