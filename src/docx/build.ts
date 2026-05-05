import JSZip from "jszip";
import { mkdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";

import { renderXmlDocument, type XmlNode, xml } from "../xml.js";
import { CONTENT_TYPES, NS, RELATIONSHIP_TYPES } from "./namespaces.js";
import type {
  Alignment,
  Block,
  DocxDocument,
  DocxLayout,
  DocxSection,
  FieldRun,
  FootnoteRun,
  HyperlinkRun,
  Inline,
  PageMargins,
  PageNumberFormat,
  Paragraph,
  ParagraphKind,
  TableBlock,
  TableCell,
  TextRun,
  TocBlock,
} from "./types.js";

const DEFAULT_PAGE_SIZE = {
  width: 12240,
  height: 15840,
} as const;

const DEFAULT_MARGINS: PageMargins = {
  top: 1440,
  right: 1440,
  bottom: 1440,
  left: 1440,
  header: 720,
  footer: 720,
  gutter: 0,
};

interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode?: "External";
}

interface BookmarkCounter {
  value: number;
}

interface RenderContext {
  readonly addHyperlinkRelationship: (href: string) => string;
  readonly nextBookmarkId: () => number;
  readonly registerFootnote: (paragraphs: readonly Paragraph[]) => number;
}

interface FootnoteEntry {
  readonly id: number;
  readonly paragraphs: readonly Paragraph[];
}

interface SectionReferences {
  readonly headerRelationshipId?: string;
  readonly headerPath?: string;
  readonly footerRelationshipId?: string;
  readonly footerPath?: string;
}

class RelationshipRegistry {
  private nextId = 1;
  private readonly relationships: Relationship[] = [];

  add(type: string, target: string, targetMode?: "External"): string {
    const id = `rId${this.nextId++}`;

    this.relationships.push({
      id,
      type,
      target,
      ...(targetMode ? { targetMode } : {}),
    });

    return id;
  }

  all(): readonly Relationship[] {
    return this.relationships;
  }

  hasEntries(): boolean {
    return this.relationships.length > 0;
  }
}

class FootnoteRegistry {
  private nextId = 2;
  private readonly footnotes: FootnoteEntry[] = [];

  add(paragraphs: readonly Paragraph[]): number {
    const id = this.nextId++;
    this.footnotes.push({ id, paragraphs });
    return id;
  }

  all(): readonly FootnoteEntry[] {
    return this.footnotes;
  }

  hasEntries(): boolean {
    return this.footnotes.length > 0;
  }
}

export async function createDocx(document: DocxDocument): Promise<Buffer> {
  const zip = new JSZip();
  const timestamp = new Date().toISOString();
  const sections = normalizeSections(document);
  const hasNumbering = sections.some(
    (section) =>
      containsListFormatting(section.blocks) ||
      containsListFormatting(section.header?.blocks ?? []) ||
      containsListFormatting(section.footer?.blocks ?? []),
  );

  const mainRelationships = new RelationshipRegistry();
  const bookmarkCounter: BookmarkCounter = { value: 0 };
  const footnoteRegistry = new FootnoteRegistry();
  const mainContext = createRenderContext(mainRelationships, bookmarkCounter, footnoteRegistry);

  mainRelationships.add(RELATIONSHIP_TYPES.styles, "styles.xml");
  mainRelationships.add(RELATIONSHIP_TYPES.settings, "settings.xml");

  if (hasNumbering) {
    mainRelationships.add(RELATIONSHIP_TYPES.numbering, "numbering.xml");
  }

  let headerIndex = 1;
  let footerIndex = 1;

  const sectionReferences: readonly SectionReferences[] = sections.map((section) => {
    const headerPath = section.header ? `word/header${headerIndex++}.xml` : undefined;
    const footerPath = section.footer ? `word/footer${footerIndex++}.xml` : undefined;

    const headerRelationshipId = headerPath
      ? mainRelationships.add(
          RELATIONSHIP_TYPES.header,
          headerPath.replace(/^word\//, ""),
        )
      : undefined;
    const footerRelationshipId = footerPath
      ? mainRelationships.add(
          RELATIONSHIP_TYPES.footer,
          footerPath.replace(/^word\//, ""),
        )
      : undefined;

    return {
      ...(headerRelationshipId ? { headerRelationshipId } : {}),
      ...(headerPath ? { headerPath } : {}),
      ...(footerRelationshipId ? { footerRelationshipId } : {}),
      ...(footerPath ? { footerPath } : {}),
    };
  });

  const documentXml = buildDocument(document, sections, sectionReferences, mainContext);
  const hasFootnotes = footnoteRegistry.hasEntries();

  if (hasFootnotes) {
    mainRelationships.add(RELATIONSHIP_TYPES.footnotes, "footnotes.xml");
  }

  addXml(zip, "_rels/.rels", buildRootRelationships());
  addXml(zip, "docProps/core.xml", buildCoreProperties(document, timestamp));
  addXml(zip, "docProps/app.xml", buildExtendedProperties());
  addXml(zip, "word/document.xml", documentXml);
  addXml(zip, "word/styles.xml", buildStyles());
  addXml(
    zip,
    "word/settings.xml",
    buildSettings(document.updateFieldsOnOpen !== false, hasFootnotes),
  );

  if (hasNumbering) {
    addXml(zip, "word/numbering.xml", buildNumbering());
  }

  if (hasFootnotes) {
    const footnotePart = buildFootnotes(footnoteRegistry.all(), bookmarkCounter);
    addXml(zip, "word/footnotes.xml", footnotePart.root);

    if (footnotePart.relationships.length > 0) {
      addXml(zip, "word/_rels/footnotes.xml.rels", buildRelationships(footnotePart.relationships));
    }
  }

  for (const [index, section] of sections.entries()) {
    const references = sectionReferences[index];

    if (!references) {
      throw new Error(`Missing section references for section ${index}.`);
    }

    if (section.header && references.headerPath) {
      const headerRelationships = new RelationshipRegistry();
      const headerContext = createRenderContext(headerRelationships, bookmarkCounter, footnoteRegistry);

      addXml(
        zip,
        references.headerPath,
        buildStoryPart("w:hdr", section.header.blocks, headerContext),
      );

      if (headerRelationships.hasEntries()) {
        addXml(
          zip,
          references.headerPath.replace(/^word\//, "word/_rels/") + ".rels",
          buildRelationships(headerRelationships.all()),
        );
      }
    }

    if (section.footer && references.footerPath) {
      const footerRelationships = new RelationshipRegistry();
      const footerContext = createRenderContext(footerRelationships, bookmarkCounter, footnoteRegistry);

      addXml(
        zip,
        references.footerPath,
        buildStoryPart("w:ftr", section.footer.blocks, footerContext),
      );

      if (footerRelationships.hasEntries()) {
        addXml(
          zip,
          references.footerPath.replace(/^word\//, "word/_rels/") + ".rels",
          buildRelationships(footerRelationships.all()),
        );
      }
    }
  }

  addXml(zip, "word/_rels/document.xml.rels", buildRelationships(mainRelationships.all()));
  addXml(
    zip,
    "[Content_Types].xml",
    buildContentTypes({
      hasSettings: true,
      hasNumbering,
      headerPaths: sectionReferences
        .map((reference) => reference.headerPath)
        .filter((path): path is string => !!path),
      footerPaths: sectionReferences
        .map((reference) => reference.footerPath)
        .filter((path): path is string => !!path),
      hasFootnotes,
    }),
  );

  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

export async function writeDocx(document: DocxDocument, outputPath: string): Promise<void> {
  const buffer = await createDocx(document);
  await mkdir(dirname(outputPath), { recursive: true });
  await writeFile(outputPath, buffer);
}

function addXml(zip: JSZip, path: string, root: XmlNode): void {
  zip.file(path, renderXmlDocument(root));
}

function createRenderContext(
  relationships: RelationshipRegistry,
  bookmarkCounter: BookmarkCounter,
  footnotes?: FootnoteRegistry,
): RenderContext {
  return {
    addHyperlinkRelationship: (href) =>
      relationships.add(RELATIONSHIP_TYPES.hyperlink, href, "External"),
    nextBookmarkId: () => bookmarkCounter.value++,
    registerFootnote: (paragraphs) => {
      if (!footnotes) {
        throw new Error("Footnotes are not supported in this document part.");
      }

      return footnotes.add(paragraphs);
    },
  };
}

function normalizeSections(document: DocxDocument): readonly DocxSection[] {
  if (document.sections && document.sections.length > 0) {
    return document.sections;
  }

  return [
    {
      blocks: normalizeBlocks(document),
      ...(document.header ? { header: document.header } : {}),
      ...(document.footer ? { footer: document.footer } : {}),
      ...(document.layout ? { layout: document.layout } : {}),
    },
  ];
}

function normalizeBlocks(document: DocxDocument): readonly Block[] {
  if (document.blocks) {
    return document.blocks;
  }

  return document.paragraphs ?? [];
}

function containsListFormatting(blocks: readonly Block[]): boolean {
  for (const block of blocks) {
    if (isTableBlock(block)) {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          if (cell.paragraphs.some((paragraph) => paragraph.list)) {
            return true;
          }
        }
      }

      continue;
    }

    if (isParagraphBlock(block) && block.list) {
      return true;
    }
  }

  return false;
}

function buildContentTypes(options: {
  hasSettings: boolean;
  hasNumbering: boolean;
  headerPaths: readonly string[];
  footerPaths: readonly string[];
  hasFootnotes: boolean;
}): XmlNode {
  const overrides: XmlNode[] = [
    xml("Override", {
      PartName: "/word/document.xml",
      ContentType: CONTENT_TYPES.document,
    }),
    xml("Override", {
      PartName: "/word/styles.xml",
      ContentType: CONTENT_TYPES.styles,
    }),
    xml("Override", {
      PartName: "/docProps/core.xml",
      ContentType: CONTENT_TYPES.coreProperties,
    }),
    xml("Override", {
      PartName: "/docProps/app.xml",
      ContentType: CONTENT_TYPES.extendedProperties,
    }),
  ];

  if (options.hasSettings) {
    overrides.push(
      xml("Override", {
        PartName: "/word/settings.xml",
        ContentType: CONTENT_TYPES.settings,
      }),
    );
  }

  if (options.hasNumbering) {
    overrides.push(
      xml("Override", {
        PartName: "/word/numbering.xml",
        ContentType: CONTENT_TYPES.numbering,
      }),
    );
  }

  for (const headerPath of options.headerPaths) {
    overrides.push(
      xml("Override", {
        PartName: `/${headerPath.replace(/\\/g, "/")}`,
        ContentType: CONTENT_TYPES.header,
      }),
    );
  }

  for (const footerPath of options.footerPaths) {
    overrides.push(
      xml("Override", {
        PartName: `/${footerPath.replace(/\\/g, "/")}`,
        ContentType: CONTENT_TYPES.footer,
      }),
    );
  }

  if (options.hasFootnotes) {
    overrides.push(
      xml("Override", {
        PartName: "/word/footnotes.xml",
        ContentType: CONTENT_TYPES.footnotes,
      }),
    );
  }

  return xml("Types", { xmlns: NS.contentTypes }, [
    xml("Default", { Extension: "rels", ContentType: CONTENT_TYPES.relationships }),
    xml("Default", { Extension: "xml", ContentType: CONTENT_TYPES.xml }),
    ...overrides,
  ]);
}

function buildRootRelationships(): XmlNode {
  return xml("Relationships", { xmlns: NS.packageRelationships }, [
    xml("Relationship", {
      Id: "rId1",
      Type: RELATIONSHIP_TYPES.officeDocument,
      Target: "word/document.xml",
    }),
    xml("Relationship", {
      Id: "rId2",
      Type: RELATIONSHIP_TYPES.metadataCoreProperties,
      Target: "docProps/core.xml",
    }),
    xml("Relationship", {
      Id: "rId3",
      Type: RELATIONSHIP_TYPES.extendedProperties,
      Target: "docProps/app.xml",
    }),
  ]);
}

function buildRelationships(relationships: readonly Relationship[]): XmlNode {
  return xml(
    "Relationships",
    { xmlns: NS.packageRelationships },
    relationships.map((relationship) =>
      xml("Relationship", {
        Id: relationship.id,
        Type: relationship.type,
        Target: relationship.target,
        ...(relationship.targetMode ? { TargetMode: relationship.targetMode } : {}),
      }),
    ),
  );
}

function buildCoreProperties(document: DocxDocument, timestamp: string): XmlNode {
  return xml(
    "cp:coreProperties",
    {
      "xmlns:cp": NS.coreProperties,
      "xmlns:dc": NS.dublinCore,
      "xmlns:dcterms": NS.dublinCoreTerms,
      "xmlns:dcmitype": NS.dublinCoreType,
      "xmlns:xsi": NS.xsi,
    },
    [
      xml("dc:title", undefined, [document.title ?? "Untitled document"]),
      xml("dc:subject", undefined, [document.subject ?? "Generated DOCX"]),
      xml("dc:creator", undefined, [document.creator ?? "TSOOXML"]),
      xml("cp:lastModifiedBy", undefined, [document.creator ?? "TSOOXML"]),
      xml("dc:description", undefined, [
        document.description ?? "Generated by a TypeScript OOXML builder",
      ]),
      xml("dcterms:created", { "xsi:type": "dcterms:W3CDTF" }, [timestamp]),
      xml("dcterms:modified", { "xsi:type": "dcterms:W3CDTF" }, [timestamp]),
    ],
  );
}

function buildExtendedProperties(): XmlNode {
  return xml(
    "Properties",
    {
      xmlns: NS.extendedProperties,
      "xmlns:vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    },
    [
      xml("Application", undefined, ["TSOOXML DOCX"]),
      xml("DocSecurity", undefined, ["0"]),
      xml("ScaleCrop", undefined, ["false"]),
      xml("Company", undefined, [""]),
      xml("LinksUpToDate", undefined, ["false"]),
      xml("SharedDoc", undefined, ["false"]),
      xml("HyperlinksChanged", undefined, ["false"]),
      xml("AppVersion", undefined, ["1.0"]),
    ],
  );
}

function buildDocument(
  document: DocxDocument,
  sections: readonly DocxSection[],
  sectionReferences: readonly SectionReferences[],
  context: RenderContext,
): XmlNode {
  void document;

  const bodyChildren: XmlNode[] = [];

  for (const [index, section] of sections.entries()) {
    const references = sectionReferences[index];

    if (!references) {
      throw new Error(`Missing section references for section ${index}.`);
    }

    const blockNodes = renderBlocks(section.blocks, context);
    const isFinalSection = index === sections.length - 1;

    bodyChildren.push(...blockNodes);

    if (isFinalSection) {
      bodyChildren.push(buildSectionProperties(section, references, true));
    } else {
      bodyChildren.push(buildSectionBreakParagraph(section, references));
    }
  }

  return xml(
    "w:document",
    {
      "xmlns:w": NS.wordprocessingml,
      "xmlns:r": NS.officeDocumentRelationships,
    },
    [xml("w:body", undefined, bodyChildren)],
  );
}

function buildStoryPart(tagName: "w:hdr" | "w:ftr", blocks: readonly Block[], context: RenderContext): XmlNode {
  return xml(
    tagName,
    {
      "xmlns:w": NS.wordprocessingml,
      "xmlns:r": NS.officeDocumentRelationships,
    },
    blocks.length > 0 ? renderBlocks(blocks, context) : [xml("w:p")],
  );
}

function buildSectionBreakParagraph(section: DocxSection, references: SectionReferences): XmlNode {
  return xml("w:p", undefined, [
    xml("w:pPr", undefined, [buildSectionProperties(section, references, false)]),
  ]);
}

function renderBlocks(blocks: readonly Block[], context: RenderContext): XmlNode[] {
  return blocks.flatMap((block) => {
    if (isTableBlock(block)) {
      return [buildTable(block, context)];
    }

    if (isTocBlock(block)) {
      return buildToc(block, context);
    }

    if (isPageBreakBlock(block)) {
      return [buildPageBreakParagraph()];
    }

    if (isParagraphBlock(block)) {
      return [buildParagraph(block, context)];
    }

    return [];
  });
}

function buildParagraph(paragraph: Paragraph, context: RenderContext): XmlNode {
  const properties = buildParagraphProperties(paragraph);
  const children: XmlNode[] = [];

  if (properties.length > 0) {
    children.push(xml("w:pPr", undefined, properties));
  }

  if (paragraph.bookmark) {
    const bookmarkId = context.nextBookmarkId();
    children.push(
      xml("w:bookmarkStart", {
        "w:id": bookmarkId,
        "w:name": paragraph.bookmark,
      }),
    );
    children.push(...buildInlineNodes(paragraph.runs, context));
    children.push(xml("w:bookmarkEnd", { "w:id": bookmarkId }));
  } else {
    children.push(...buildInlineNodes(paragraph.runs, context));
  }

  if (paragraph.runs.length === 0) {
    children.push(xml("w:r"));
  }

  return xml("w:p", undefined, children);
}

function buildParagraphProperties(paragraph: Paragraph): XmlNode[] {
  const properties: XmlNode[] = [];
  const styleId = paragraph.styleId ?? mapParagraphKindToStyle(paragraph.kind);

  if (styleId) {
    properties.push(xml("w:pStyle", { "w:val": styleId }));
  }

  if (paragraph.alignment) {
    properties.push(xml("w:jc", { "w:val": mapParagraphAlignment(paragraph.alignment, paragraph.rtl) }));
  }

  if (paragraph.rtl) {
    properties.push(xml("w:bidi"));
  }

  if (
    paragraph.spacingBefore !== undefined ||
    paragraph.spacingAfter !== undefined ||
    paragraph.lineSpacing !== undefined
  ) {
    properties.push(
      xml("w:spacing", {
        ...(paragraph.spacingBefore !== undefined ? { "w:before": paragraph.spacingBefore } : {}),
        ...(paragraph.spacingAfter !== undefined ? { "w:after": paragraph.spacingAfter } : {}),
        ...(paragraph.lineSpacing !== undefined
          ? { "w:line": paragraph.lineSpacing, "w:lineRule": "auto" }
          : {}),
      }),
    );
  }

  if (paragraph.indentLeft !== undefined || paragraph.indentRight !== undefined) {
    properties.push(
      xml("w:ind", {
        ...(paragraph.indentLeft !== undefined ? { "w:left": paragraph.indentLeft } : {}),
        ...(paragraph.indentRight !== undefined ? { "w:right": paragraph.indentRight } : {}),
      }),
    );
  }

  if (paragraph.list) {
    properties.push(
      xml("w:numPr", undefined, [
        xml("w:ilvl", { "w:val": paragraph.list.level ?? 0 }),
        xml("w:numId", { "w:val": paragraph.list.kind === "bullet" ? 1 : 2 }),
      ]),
    );
  }

  if (paragraph.pageBreakBefore) {
    properties.push(xml("w:pageBreakBefore"));
  }

  return properties;
}

function buildInlineNodes(runs: readonly Inline[], context: RenderContext): XmlNode[] {
  return runs.map((run) => {
    if (isFieldRun(run)) {
      return buildField(run);
    }

    if (isFootnoteRun(run)) {
      return buildFootnoteReference(run, context);
    }

    if (isHyperlinkRun(run)) {
      return buildHyperlink(run, context);
    }

    return buildTextRun(run);
  });
}

function buildTextRun(run: TextRun): XmlNode {
  const properties = buildRunProperties(run);
  const children: XmlNode[] = [];

  if (properties.length > 0) {
    children.push(xml("w:rPr", undefined, properties));
  }

  children.push(
    xml(
      "w:t",
      run.text.startsWith(" ") || run.text.endsWith(" ") ? { "xml:space": "preserve" } : undefined,
      [run.text],
    ),
  );

  return xml("w:r", undefined, children);
}

function buildRunProperties(run: TextRun): XmlNode[] {
  const properties: XmlNode[] = [];

  if (run.styleId) {
    properties.push(xml("w:rStyle", { "w:val": run.styleId }));
  }

  if (run.bold) {
    properties.push(xml("w:b"));
  }

  if (run.italic) {
    properties.push(xml("w:i"));
  }

  if (run.underline) {
    properties.push(xml("w:u", { "w:val": "single" }));
  }

  if (run.strike) {
    properties.push(xml("w:strike"));
  }

  if (run.subscript || run.superscript) {
    properties.push(
      xml("w:vertAlign", {
        "w:val": run.superscript ? "superscript" : "subscript",
      }),
    );
  }

  if (run.color) {
    properties.push(xml("w:color", { "w:val": normalizeHexColor(run.color) }));
  }

  if (run.highlight) {
    properties.push(xml("w:highlight", { "w:val": run.highlight }));
  }

  if (run.fontName) {
    properties.push(
      xml("w:rFonts", {
        "w:ascii": run.fontName,
        "w:hAnsi": run.fontName,
        "w:cs": run.fontName,
      }),
    );
  }

  if (run.fontSize !== undefined) {
    const size = Math.round(run.fontSize * 2);
    properties.push(xml("w:sz", { "w:val": size }));
    properties.push(xml("w:szCs", { "w:val": size }));
  }

  if (run.rtl) {
    properties.push(xml("w:rtl"));
  }

  return properties;
}

function buildHyperlink(run: HyperlinkRun, context: RenderContext): XmlNode {
  const relationshipId = context.addHyperlinkRelationship(run.href);
  const hyperlinkRun: TextRun = {
    text: run.text,
    ...(run.bold !== undefined ? { bold: run.bold } : {}),
    ...(run.italic !== undefined ? { italic: run.italic } : {}),
    ...(run.underline !== undefined ? { underline: run.underline } : {}),
    ...(run.strike !== undefined ? { strike: run.strike } : {}),
    ...(run.subscript !== undefined ? { subscript: run.subscript } : {}),
    ...(run.superscript !== undefined ? { superscript: run.superscript } : {}),
    ...(run.color ? { color: run.color } : {}),
    ...(run.highlight ? { highlight: run.highlight } : {}),
    ...(run.fontName ? { fontName: run.fontName } : {}),
    ...(run.fontSize !== undefined ? { fontSize: run.fontSize } : {}),
    ...(run.rtl !== undefined ? { rtl: run.rtl } : {}),
    styleId: run.styleId ?? "Hyperlink",
  };

  return xml("w:hyperlink", { "r:id": relationshipId }, [buildTextRun(hyperlinkRun)]);
}

function buildField(run: FieldRun): XmlNode {
  const fallbackText = run.fallbackText ?? "";
  const children = fallbackText
    ? [
        xml("w:r", undefined, [
          xml(
            "w:t",
            fallbackText.startsWith(" ") || fallbackText.endsWith(" ")
              ? { "xml:space": "preserve" }
              : undefined,
            [fallbackText],
          ),
        ]),
      ]
    : [];

  return xml("w:fldSimple", { "w:instr": run.instruction }, children);
}

function buildFootnoteReference(run: FootnoteRun, context: RenderContext): XmlNode {
  const footnoteId = context.registerFootnote(run.paragraphs);

  return xml("w:r", undefined, [
    xml("w:rPr", undefined, [xml("w:rStyle", { "w:val": "FootnoteReference" })]),
    xml("w:footnoteReference", { "w:id": footnoteId }),
  ]);
}

function buildPageBreakParagraph(): XmlNode {
  return xml("w:p", undefined, [xml("w:r", undefined, [xml("w:br", { "w:type": "page" })])]);
}

function buildToc(block: TocBlock, context: RenderContext): XmlNode[] {
  const nodes: XmlNode[] = [];

  if (block.title) {
    nodes.push(
      buildParagraph(
        {
          kind: "heading1",
          runs: [{ text: block.title }],
          ...(block.rtl !== undefined ? { rtl: block.rtl } : {}),
          ...(block.alignment ? { alignment: block.alignment } : block.rtl ? { alignment: "right" } : {}),
        },
        context,
      ),
    );
  }

  const captionLabel = block.captionLabel?.trim();
  const levels = block.levels ?? "1-3";
  const instruction = captionLabel
    ? ` TOC \\h \\z \\c "${escapeFieldArgument(captionLabel)}" `
    : ` TOC \\o "${levels}" \\h \\z \\u `;
  const placeholderText =
    block.placeholderText ??
    (block.rtl
      ? "سيُحدَّث هذا الفهرس تلقائيًا عند تحديث الحقول في Microsoft Word."
      : "Table of contents will populate when fields are updated in Word.");
  const paragraphProperties: XmlNode[] = [];

  if (block.alignment) {
    paragraphProperties.push(
      xml("w:jc", { "w:val": mapParagraphAlignment(block.alignment, block.rtl) }),
    );
  } else if (block.rtl) {
    paragraphProperties.push(xml("w:jc", { "w:val": "left" }));
  }

  if (block.rtl) {
    paragraphProperties.push(xml("w:bidi"));
  }

  nodes.push(
    xml("w:p", undefined, [
      ...(paragraphProperties.length > 0 ? [xml("w:pPr", undefined, paragraphProperties)] : []),
      xml("w:r", undefined, [xml("w:fldChar", { "w:fldCharType": "begin" })]),
      xml("w:r", undefined, [
        xml("w:instrText", { "xml:space": "preserve" }, [instruction]),
      ]),
      xml("w:r", undefined, [xml("w:fldChar", { "w:fldCharType": "separate" })]),
      xml("w:r", undefined, [
        xml(
          "w:t",
          placeholderText.startsWith(" ") || placeholderText.endsWith(" ")
            ? { "xml:space": "preserve" }
            : undefined,
          [placeholderText],
        ),
      ]),
      xml("w:r", undefined, [xml("w:fldChar", { "w:fldCharType": "end" })]),
    ]),
  );

  return nodes;
}

function buildTable(table: TableBlock, context: RenderContext): XmlNode {
  const columnCount = Math.max(...table.rows.map((row) => row.cells.length), 1);
  const tableWidth = table.widthPercent ?? 100;

  return xml("w:tbl", undefined, [
    xml("w:tblPr", undefined, [
      xml("w:tblW", { "w:w": percentToFiftieths(tableWidth), "w:type": "pct" }),
      ...(table.rtl ? [xml("w:bidiVisual")] : []),
      ...((table.rtl || table.alignment === "right")
        ? [xml("w:tblInd", { "w:w": 0, "w:type": "dxa" })]
        : []),
      xml("w:tblBorders", undefined, [
        xml("w:top", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
        xml("w:left", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
        xml("w:bottom", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
        xml("w:right", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
        xml("w:insideH", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
        xml("w:insideV", { "w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "auto" }),
      ]),
      ...(table.alignment ? [xml("w:jc", { "w:val": table.alignment })] : []),
    ]),
    xml(
      "w:tblGrid",
      undefined,
      Array.from({ length: columnCount }, () =>
        xml("w:gridCol", { "w:w": Math.floor(9000 / columnCount) }),
      ),
    ),
    ...table.rows.map((row) =>
      xml("w:tr", undefined, [
        ...(row.header ? [xml("w:trPr", undefined, [xml("w:tblHeader")])] : []),
        ...row.cells.map((cell) => buildTableCell(cell, context, row.header)),
      ]),
    ),
  ]);
}

function buildTableCell(cell: TableCell, context: RenderContext, isHeaderRow?: boolean): XmlNode {
  const properties: XmlNode[] = [];

  if (cell.widthPercent !== undefined) {
    properties.push(
      xml("w:tcW", {
        "w:w": percentToFiftieths(cell.widthPercent),
        "w:type": "pct",
      }),
    );
  }

  if (cell.shading || isHeaderRow) {
    properties.push(
      xml("w:shd", {
        "w:val": "clear",
        "w:color": "auto",
        "w:fill": normalizeHexColor(cell.shading ?? "D9EAF7"),
      }),
    );
  }

  const paragraphs =
    cell.paragraphs.length > 0
      ? cell.paragraphs.map((paragraph) => buildParagraph(paragraph, context))
      : [xml("w:p")];

  return xml("w:tc", undefined, [
    ...(properties.length > 0 ? [xml("w:tcPr", undefined, properties)] : []),
    ...paragraphs,
  ]);
}

function buildSectionProperties(
  section: DocxSection,
  references: SectionReferences,
  isFinalSection: boolean,
): XmlNode {
  const pageSize = resolvePageSize(section.layout);
  const margins = { ...DEFAULT_MARGINS, ...(section.layout?.margins ?? {}) };
  const sectionChildren: XmlNode[] = [];

  if (references.headerRelationshipId) {
    sectionChildren.push(
      xml("w:headerReference", {
        "w:type": "default",
        "r:id": references.headerRelationshipId,
      }),
    );
  }

  if (references.footerRelationshipId) {
    sectionChildren.push(
      xml("w:footerReference", {
        "w:type": "default",
        "r:id": references.footerRelationshipId,
      }),
    );
  }

  if (!isFinalSection) {
    sectionChildren.push(
      xml("w:type", {
        "w:val": mapSectionBreakType(section.breakType ?? "nextPage"),
      }),
    );
  }

  sectionChildren.push(
    xml("w:pgSz", {
      "w:w": pageSize.width,
      "w:h": pageSize.height,
      ...(section.layout?.orientation === "landscape" ? { "w:orient": "landscape" } : {}),
    }),
  );
  sectionChildren.push(
    xml("w:pgMar", {
      "w:top": margins.top,
      "w:right": margins.right,
      "w:bottom": margins.bottom,
      "w:left": margins.left,
      "w:header": margins.header,
      "w:footer": margins.footer,
      "w:gutter": margins.gutter,
    }),
  );

  if (section.pageNumbering) {
    sectionChildren.push(
      xml("w:pgNumType", {
        ...(section.pageNumbering.format
          ? { "w:fmt": mapPageNumberFormat(section.pageNumbering.format) }
          : {}),
        ...(section.pageNumbering.start !== undefined
          ? { "w:start": section.pageNumbering.start }
          : {}),
      }),
    );
  }

  if (section.restartFootnotesEachPage) {
    sectionChildren.push(
      xml("w:footnotePr", undefined, [
        xml("w:numRestart", { "w:val": "eachPage" }),
        xml("w:numStart", { "w:val": 1 }),
      ]),
    );
  }

  if (section.rtl) {
    sectionChildren.push(xml("w:bidi"));
  }

  return xml("w:sectPr", undefined, sectionChildren);
}

function buildStyles(): XmlNode {
  return xml(
    "w:styles",
    {
      "xmlns:w": NS.wordprocessingml,
      "xmlns:r": NS.officeDocumentRelationships,
    },
    [
      xml("w:docDefaults", undefined, [
        xml("w:rPrDefault", undefined, [
          xml("w:rPr", undefined, [
            xml("w:rFonts", {
              "w:ascii": "Times New Roman",
              "w:hAnsi": "Times New Roman",
              "w:cs": "Times New Roman",
            }),
            xml("w:sz", { "w:val": 24 }),
            xml("w:szCs", { "w:val": 24 }),
            xml("w:lang", { "w:val": "en-US", "w:bidi": "ar-DZ" }),
          ]),
        ]),
        xml("w:pPrDefault", undefined, [
          xml("w:pPr", undefined, [xml("w:spacing", { "w:after": 160, "w:line": 360, "w:lineRule": "auto" })]),
        ]),
      ]),
      buildParagraphStyle("Normal", "Normal", {
        isDefault: true,
        alignment: "right",
        rtl: true,
      }),
      buildParagraphStyle("NoSpacing", "No Spacing", {
        basedOn: "Normal",
        alignment: "right",
        rtl: true,
        spacingAfter: 0,
        lineSpacing: 240,
      }),
      buildParagraphStyle("Title", "Title", {
        basedOn: "Normal",
        next: "Subtitle",
        alignment: "center",
        spacingBefore: 200,
        spacingAfter: 80,
        bold: true,
        size: 36,
        color: "1F4E78",
      }),
      buildParagraphStyle("Subtitle", "Subtitle", {
        basedOn: "Normal",
        next: "Normal",
        alignment: "center",
        spacingAfter: 240,
        italic: true,
        size: 18,
        color: "5B7D95",
      }),
      buildParagraphStyle("Heading1", "heading 1", {
        basedOn: "Normal",
        next: "Normal",
        alignment: "right",
        rtl: true,
        spacingBefore: 480,
        spacingAfter: 120,
        bold: true,
        size: 28,
      }),
      buildParagraphStyle("Heading2", "heading 2", {
        basedOn: "Normal",
        next: "Normal",
        alignment: "right",
        rtl: true,
        spacingBefore: 320,
        spacingAfter: 80,
        bold: true,
        size: 24,
      }),
      buildParagraphStyle("Heading3", "heading 3", {
        basedOn: "Normal",
        next: "Normal",
        alignment: "right",
        rtl: true,
        spacingBefore: 240,
        spacingAfter: 60,
        bold: true,
        size: 22,
      }),
      buildParagraphStyle("Heading4", "heading 4", {
        basedOn: "Normal",
        next: "Normal",
        alignment: "right",
        rtl: true,
        spacingBefore: 160,
        spacingAfter: 40,
        bold: true,
        size: 20,
      }),
      buildParagraphStyle("FootnoteText", "Footnote Text", {
        basedOn: "Normal",
        alignment: "right",
        rtl: true,
        spacingAfter: 0,
        lineSpacing: 240,
        size: 10,
      }),
      buildCharacterStyle("Emphasis", "Emphasis", {
        italic: true,
      }),
      buildCharacterStyle("Strong", "Strong", {
        bold: true,
      }),
      buildCharacterStyle("Hyperlink", "Hyperlink", {
        color: "0563C1",
        underline: true,
      }),
      buildCharacterStyle("FootnoteReference", "Footnote Reference", {
        superscript: true,
        size: 10,
      }),
    ],
  );
}

function buildParagraphStyle(
  styleId: string,
  name: string,
  options: {
    isDefault?: boolean;
    basedOn?: string;
    next?: string;
    alignment?: Alignment;
    rtl?: boolean;
    spacingBefore?: number;
    spacingAfter?: number;
    lineSpacing?: number;
    bold?: boolean;
    italic?: boolean;
    size?: number;
    color?: string;
  },
): XmlNode {
  const paragraphProperties: XmlNode[] = [];
  const runProperties: XmlNode[] = [];

  if (
    options.spacingBefore !== undefined ||
    options.spacingAfter !== undefined ||
    options.lineSpacing !== undefined
  ) {
    paragraphProperties.push(
      xml("w:spacing", {
        ...(options.spacingBefore !== undefined ? { "w:before": options.spacingBefore } : {}),
        ...(options.spacingAfter !== undefined ? { "w:after": options.spacingAfter } : {}),
        ...(options.lineSpacing !== undefined
          ? { "w:line": options.lineSpacing, "w:lineRule": "auto" }
          : {}),
      }),
    );
  }

  if (options.alignment) {
    paragraphProperties.push(
      xml("w:jc", { "w:val": mapParagraphAlignment(options.alignment, options.rtl) }),
    );
  }

  if (options.bold) {
    runProperties.push(xml("w:b"));
  }

  if (options.italic) {
    runProperties.push(xml("w:i"));
  }

  if (options.size !== undefined) {
    const size = Math.round(options.size * 2);
    runProperties.push(xml("w:sz", { "w:val": size }));
    runProperties.push(xml("w:szCs", { "w:val": size }));
  }

  if (options.color) {
    runProperties.push(xml("w:color", { "w:val": normalizeHexColor(options.color) }));
  }

  return xml(
    "w:style",
    {
      "w:type": "paragraph",
      "w:styleId": styleId,
      ...(options.isDefault ? { "w:default": "1" } : {}),
    },
    [
      xml("w:name", { "w:val": name }),
      ...(options.basedOn ? [xml("w:basedOn", { "w:val": options.basedOn })] : []),
      ...(options.next ? [xml("w:next", { "w:val": options.next })] : []),
      xml("w:qFormat"),
      ...(paragraphProperties.length > 0 ? [xml("w:pPr", undefined, paragraphProperties)] : []),
      ...(runProperties.length > 0 ? [xml("w:rPr", undefined, runProperties)] : []),
    ],
  );
}

function buildCharacterStyle(
  styleId: string,
  name: string,
  options: {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    color?: string;
    superscript?: boolean;
    size?: number;
  },
): XmlNode {
  const runProperties: XmlNode[] = [];

  if (options.bold) {
    runProperties.push(xml("w:b"));
  }

  if (options.italic) {
    runProperties.push(xml("w:i"));
  }

  if (options.underline) {
    runProperties.push(xml("w:u", { "w:val": "single" }));
  }

  if (options.color) {
    runProperties.push(xml("w:color", { "w:val": normalizeHexColor(options.color) }));
  }

  if (options.superscript) {
    runProperties.push(xml("w:vertAlign", { "w:val": "superscript" }));
  }

  if (options.size !== undefined) {
    const size = Math.round(options.size * 2);
    runProperties.push(xml("w:sz", { "w:val": size }));
    runProperties.push(xml("w:szCs", { "w:val": size }));
  }

  return xml(
    "w:style",
    {
      "w:type": "character",
      "w:styleId": styleId,
    },
    [
      xml("w:name", { "w:val": name }),
      xml("w:qFormat"),
      xml("w:rPr", undefined, runProperties),
    ],
  );
}

function buildSettings(updateFieldsOnOpen: boolean, hasFootnotes: boolean): XmlNode {
  return xml(
    "w:settings",
    { "xmlns:w": NS.wordprocessingml },
    [
      xml("w:updateFields", { "w:val": updateFieldsOnOpen ? "true" : "false" }),
      ...(hasFootnotes
        ? [
            xml("w:footnotePr", undefined, [
              xml("w:footnote", { "w:id": 0 }),
              xml("w:footnote", { "w:id": 1 }),
            ]),
          ]
        : []),
    ],
  );
}

function buildFootnotes(
  entries: readonly FootnoteEntry[],
  bookmarkCounter: BookmarkCounter,
): { root: XmlNode; relationships: readonly Relationship[] } {
  const relationships = new RelationshipRegistry();
  const context = createRenderContext(relationships, bookmarkCounter);

  return {
    root: xml(
      "w:footnotes",
      {
        "xmlns:w": NS.wordprocessingml,
        "xmlns:r": NS.officeDocumentRelationships,
      },
      [
        xml("w:footnote", { "w:type": "separator", "w:id": 0 }, [
          buildFootnoteSeparatorParagraph("separator"),
        ]),
        xml("w:footnote", { "w:type": "continuationSeparator", "w:id": 1 }, [
          buildFootnoteSeparatorParagraph("continuationSeparator"),
        ]),
        ...entries.map((entry) => buildFootnoteEntry(entry, context)),
      ],
    ),
    relationships: relationships.all(),
  };
}

function buildFootnoteSeparatorParagraph(
  kind: "separator" | "continuationSeparator",
): XmlNode {
  return xml("w:p", undefined, [
    xml("w:pPr", undefined, [
      xml("w:jc", { "w:val": mapParagraphAlignment("right", true) }),
      xml("w:bidi"),
    ]),
    xml("w:r", undefined, [
      xml("w:rPr", undefined, [xml("w:rtl")]),
      kind === "separator" ? xml("w:separator") : xml("w:continuationSeparator"),
    ]),
  ]);
}

function buildFootnoteEntry(entry: FootnoteEntry, context: RenderContext): XmlNode {
  const paragraphs =
    entry.paragraphs.length > 0
      ? entry.paragraphs.map((paragraph, index) =>
          buildFootnoteParagraph(paragraph, context, index === 0),
        )
      : [buildFootnoteParagraph({ runs: [] }, context, true)];

  return xml("w:footnote", { "w:id": entry.id }, paragraphs);
}

function buildFootnoteParagraph(
  paragraph: Paragraph,
  context: RenderContext,
  includeReferenceMarker: boolean,
): XmlNode {
  const properties = buildParagraphProperties({
    ...paragraph,
    styleId: paragraph.styleId ?? "FootnoteText",
  });
  const children: XmlNode[] = [];

  if (properties.length > 0) {
    children.push(xml("w:pPr", undefined, properties));
  }

  if (includeReferenceMarker) {
    children.push(
      xml("w:r", undefined, [
        xml("w:rPr", undefined, [xml("w:rStyle", { "w:val": "FootnoteReference" })]),
        xml("w:footnoteRef"),
      ]),
    );

    if (paragraph.runs.length > 0) {
      children.push(xml("w:r", undefined, [xml("w:t", { "xml:space": "preserve" }, [" "])]));
    }
  }

  children.push(...buildInlineNodes(paragraph.runs, context));

  if (paragraph.runs.length === 0 && !includeReferenceMarker) {
    children.push(xml("w:r"));
  }

  return xml("w:p", undefined, children);
}

function buildNumbering(): XmlNode {
  return xml(
    "w:numbering",
    { "xmlns:w": NS.wordprocessingml },
    [
      xml("w:abstractNum", { "w:abstractNumId": 0 }, [
        xml("w:multiLevelType", { "w:val": "hybridMultilevel" }),
        ...Array.from({ length: 9 }, (_, level) =>
          xml("w:lvl", { "w:ilvl": level }, [
            xml("w:start", { "w:val": 1 }),
            xml("w:numFmt", { "w:val": "bullet" }),
            xml("w:lvlText", { "w:val": "•" }),
            xml("w:lvlJc", { "w:val": "left" }),
            xml("w:pPr", undefined, [
              xml("w:ind", { "w:left": 720 + level * 360, "w:hanging": 360 }),
            ]),
            xml("w:rPr", undefined, [
              xml("w:rFonts", {
                "w:ascii": "Symbol",
                "w:hAnsi": "Symbol",
                "w:hint": "default",
              }),
            ]),
          ]),
        ),
      ]),
      xml("w:abstractNum", { "w:abstractNumId": 1 }, [
        xml("w:multiLevelType", { "w:val": "multilevel" }),
        ...Array.from({ length: 9 }, (_, level) =>
          xml("w:lvl", { "w:ilvl": level }, [
            xml("w:start", { "w:val": 1 }),
            xml("w:numFmt", { "w:val": "decimal" }),
            xml("w:lvlText", { "w:val": `%${level + 1}.` }),
            xml("w:lvlJc", { "w:val": "left" }),
            xml("w:pPr", undefined, [
              xml("w:ind", { "w:left": 720 + level * 360, "w:hanging": 360 }),
            ]),
          ]),
        ),
      ]),
      xml("w:num", { "w:numId": 1 }, [xml("w:abstractNumId", { "w:val": 0 })]),
      xml("w:num", { "w:numId": 2 }, [xml("w:abstractNumId", { "w:val": 1 })]),
    ],
  );
}

function resolvePageSize(layout?: DocxLayout): { width: number; height: number } {
  if (layout?.pageSize) {
    return layout.pageSize;
  }

  if (layout?.orientation === "landscape") {
    return {
      width: DEFAULT_PAGE_SIZE.height,
      height: DEFAULT_PAGE_SIZE.width,
    };
  }

  return DEFAULT_PAGE_SIZE;
}

function mapParagraphKindToStyle(kind?: ParagraphKind): string | undefined {
  switch (kind) {
    case "heading1":
      return "Heading1";
    case "heading2":
      return "Heading2";
    case "heading3":
      return "Heading3";
    case "heading4":
      return "Heading4";
    case "title":
      return "Title";
    case "subtitle":
      return "Subtitle";
    case "noSpacing":
      return "NoSpacing";
    case "paragraph":
    case undefined:
      return undefined;
  }
}

function mapAlignment(alignment: Alignment): "left" | "center" | "right" | "both" {
  switch (alignment) {
    case "justify":
      return "both";
    default:
      return alignment;
  }
}

function mapParagraphAlignment(
  alignment: Alignment,
  rtl?: boolean,
): "left" | "center" | "right" | "both" {
  if (!rtl) {
    return mapAlignment(alignment);
  }

  switch (alignment) {
    case "left":
      return "right";
    case "right":
      return "left";
    case "justify":
      return "both";
    case "center":
      return "center";
  }
}

function mapPageNumberFormat(format: PageNumberFormat): string {
  switch (format) {
    case "decimal":
      return "decimal";
    case "upperRoman":
      return "upperRoman";
    case "lowerRoman":
      return "lowerRoman";
    case "upperLetter":
      return "upperLetter";
    case "lowerLetter":
      return "lowerLetter";
    case "arabicAlpha":
      return "arabicAlpha";
    case "arabicAbjad":
      return "arabicAbjad";
  }
}

function mapSectionBreakType(breakType: DocxSection["breakType"]): string {
  switch (breakType) {
    case "continuous":
      return "continuous";
    case "oddPage":
      return "oddPage";
    case "evenPage":
      return "evenPage";
    case "nextPage":
    case undefined:
      return "nextPage";
  }
}

function percentToFiftieths(percent: number): number {
  return Math.round(percent * 50);
}

function escapeFieldArgument(value: string): string {
  return value.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
}

function normalizeHexColor(color: string): string {
  return color.replace(/^#/, "").toUpperCase();
}

function isParagraphBlock(block: Block): block is Paragraph {
  return !("type" in block) || block.type === undefined || block.type === "paragraph";
}

function isTableBlock(block: Block): block is TableBlock {
  return "type" in block && block.type === "table";
}

function isTocBlock(block: Block): block is TocBlock {
  return "type" in block && block.type === "toc";
}

function isPageBreakBlock(block: Block): block is { type: "pageBreak" } {
  return "type" in block && block.type === "pageBreak";
}

function isHyperlinkRun(run: Inline): run is HyperlinkRun {
  return "type" in run && run.type === "hyperlink";
}

function isFieldRun(run: Inline): run is FieldRun {
  return "type" in run && run.type === "field";
}

function isFootnoteRun(run: Inline): run is FootnoteRun {
  return "type" in run && run.type === "footnote";
}
