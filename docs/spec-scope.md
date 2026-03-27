# Spec Scope

This project is intentionally narrower than ECMA-376 as a whole.

## Included

- OPC package assembly from Part 2
- WordprocessingML document generation from Part 1
- Transitional namespace set for practical `.docx` interoperability
- Core and extended document properties
- Styles, paragraphs, and runs
- Lists and numbering
- Tables
- Headers and footers
- Page number fields
- Hyperlinks and bookmarks
- TOC field emission
- Basic page layout controls
- RTL paragraph and run markup

## Deferred

- SpreadsheetML
- PresentationML
- Markup compatibility extensions from Part 3
- Transitional migration features from Part 4
- VML
- Custom XML parts
- Themes, comments, footnotes, endnotes, tracked revisions, images

## Minimal valid DOCX shape

The current implementation emits these package parts:

- `/[Content_Types].xml`
- `/_rels/.rels`
- `/docProps/core.xml`
- `/docProps/app.xml`
- `/word/document.xml`
- `/word/styles.xml`
- `/word/settings.xml`
- `/word/_rels/document.xml.rels`

## Future growth

The next practical additions are:

- media relationships and image parts
- richer section properties and page setup controls
- comments, footnotes, and endnotes
- references helpers such as captions and bibliography scaffolding
