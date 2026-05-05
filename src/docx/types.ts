export type Alignment = "left" | "center" | "right" | "justify";
export type ParagraphKind =
  | "paragraph"
  | "noSpacing"
  | "heading1"
  | "heading2"
  | "heading3"
  | "heading4"
  | "title"
  | "subtitle";
export type ListKind = "bullet" | "number";
export type Orientation = "portrait" | "landscape";
export type PageNumberFormat =
  | "decimal"
  | "upperRoman"
  | "lowerRoman"
  | "upperLetter"
  | "lowerLetter"
  | "arabicAlpha"
  | "arabicAbjad";
export type SectionBreakType = "nextPage" | "continuous" | "oddPage" | "evenPage";

export interface TextRun {
  readonly type?: "text";
  readonly text: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly subscript?: boolean;
  readonly superscript?: boolean;
  readonly color?: string;
  readonly highlight?: string;
  readonly fontName?: string;
  readonly fontSize?: number;
  readonly styleId?: string;
  readonly rtl?: boolean;
}

export interface HyperlinkRun extends Omit<TextRun, "type"> {
  readonly type: "hyperlink";
  readonly href: string;
}

export interface FieldRun {
  readonly type: "field";
  readonly instruction: string;
  readonly fallbackText?: string;
}

export interface FootnoteRun {
  readonly type: "footnote";
  readonly paragraphs: readonly Paragraph[];
}

export type Inline = TextRun | HyperlinkRun | FieldRun | FootnoteRun;

export interface ListOptions {
  readonly kind: ListKind;
  readonly level?: number;
}

export interface Paragraph {
  readonly type?: "paragraph";
  readonly kind?: ParagraphKind;
  readonly styleId?: string;
  readonly runs: readonly Inline[];
  readonly alignment?: Alignment;
  readonly rtl?: boolean;
  readonly spacingBefore?: number;
  readonly spacingAfter?: number;
  readonly lineSpacing?: number;
  readonly indentLeft?: number;
  readonly indentRight?: number;
  readonly list?: ListOptions;
  readonly bookmark?: string;
  readonly pageBreakBefore?: boolean;
}

export interface TableCell {
  readonly paragraphs: readonly Paragraph[];
  readonly widthPercent?: number;
  readonly shading?: string;
}

export interface TableRow {
  readonly cells: readonly TableCell[];
  readonly header?: boolean;
}

export interface TableBlock {
  readonly type: "table";
  readonly rows: readonly TableRow[];
  readonly widthPercent?: number;
  readonly alignment?: "left" | "center" | "right";
  readonly rtl?: boolean;
}

export interface TocBlock {
  readonly type: "toc";
  readonly title?: string;
  readonly levels?: string;
  readonly captionLabel?: string;
  readonly placeholderText?: string;
  readonly rtl?: boolean;
  readonly alignment?: Alignment;
}

export interface PageBreakBlock {
  readonly type: "pageBreak";
}

export type Block = Paragraph | TableBlock | TocBlock | PageBreakBlock;

export interface HeaderFooter {
  readonly blocks: readonly Block[];
}

export interface PageSize {
  readonly width: number;
  readonly height: number;
}

export interface PageMargins {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
  readonly header: number;
  readonly footer: number;
  readonly gutter: number;
}

export interface DocxLayout {
  readonly orientation?: Orientation;
  readonly pageSize?: PageSize;
  readonly margins?: Partial<PageMargins>;
}

export interface SectionPageNumbering {
  readonly format?: PageNumberFormat;
  readonly start?: number;
}

export interface DocxSection {
  readonly blocks: readonly Block[];
  readonly header?: HeaderFooter;
  readonly footer?: HeaderFooter;
  readonly layout?: DocxLayout;
  readonly pageNumbering?: SectionPageNumbering;
  readonly breakType?: SectionBreakType;
  readonly rtl?: boolean;
  readonly restartFootnotesEachPage?: boolean;
}

export interface DocxDocument {
  readonly title?: string;
  readonly subject?: string;
  readonly creator?: string;
  readonly description?: string;
  readonly paragraphs?: readonly Paragraph[];
  readonly blocks?: readonly Block[];
  readonly sections?: readonly DocxSection[];
  readonly header?: HeaderFooter;
  readonly footer?: HeaderFooter;
  readonly layout?: DocxLayout;
  readonly updateFieldsOnOpen?: boolean;
}

export interface TableOptions {
  readonly widthPercent?: number;
  readonly alignment?: "left" | "center" | "right";
  readonly rtl?: boolean;
}

export function text(textValue: string, options?: Omit<TextRun, "text" | "type">): TextRun {
  return {
    text: textValue,
    ...(options ?? {}),
  };
}

export function hyperlink(
  textValue: string,
  href: string,
  options?: Omit<HyperlinkRun, "type" | "text" | "href">,
): HyperlinkRun {
  return {
    type: "hyperlink",
    text: textValue,
    href,
    ...(options ?? {}),
  };
}

export function field(instruction: string, fallbackText?: string): FieldRun {
  return {
    type: "field",
    instruction,
    ...(fallbackText ? { fallbackText } : {}),
  };
}

export function pageNumber(fallbackText = "1"): FieldRun {
  return field(" PAGE ", fallbackText);
}

export function totalPages(fallbackText = "1"): FieldRun {
  return field(" NUMPAGES ", fallbackText);
}

export function paragraph(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("paragraph", runs);
}

export function noSpacing(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("noSpacing", runs);
}

export function heading1(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("heading1", runs);
}

export function heading2(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("heading2", runs);
}

export function heading3(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("heading3", runs);
}

export function heading4(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("heading4", runs);
}

export function title(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("title", runs);
}

export function subtitle(...runs: Array<Inline | string>): Paragraph {
  return createParagraph("subtitle", runs);
}

export function bulletItem(...runs: Array<Inline | string>): Paragraph {
  return {
    ...paragraph(...runs),
    list: { kind: "bullet", level: 0 },
  };
}

export function numberedItem(...runs: Array<Inline | string>): Paragraph {
  return {
    ...paragraph(...runs),
    list: { kind: "number", level: 0 },
  };
}

export function pageBreak(): PageBreakBlock {
  return { type: "pageBreak" };
}

export function toc(options?: {
  title?: string;
  levels?: string;
  placeholderText?: string;
  rtl?: boolean;
  alignment?: Alignment;
}): TocBlock {
  return {
    type: "toc",
    ...(options?.title ? { title: options.title } : {}),
    ...(options?.levels ? { levels: options.levels } : {}),
    ...(options?.placeholderText ? { placeholderText: options.placeholderText } : {}),
    ...(options?.rtl !== undefined ? { rtl: options.rtl } : {}),
    ...(options?.alignment ? { alignment: options.alignment } : {}),
  };
}

interface CaptionedTocOptions {
  title?: string;
  captionLabel?: string;
  placeholderText?: string;
  rtl?: boolean;
  alignment?: Alignment;
}

function captionedToc(defaultLabel: string, options?: CaptionedTocOptions): TocBlock {
  return {
    type: "toc",
    captionLabel: options?.captionLabel ?? defaultLabel,
    ...(options?.title ? { title: options.title } : {}),
    ...(options?.placeholderText ? { placeholderText: options.placeholderText } : {}),
    ...(options?.rtl !== undefined ? { rtl: options.rtl } : {}),
    ...(options?.alignment ? { alignment: options.alignment } : {}),
  };
}

export function tableOfFigures(options?: CaptionedTocOptions): TocBlock {
  return captionedToc("Figure", options);
}

export function tableOfTables(options?: CaptionedTocOptions): TocBlock {
  return captionedToc("Table", options);
}

export function tableOfAppendices(options?: CaptionedTocOptions): TocBlock {
  return captionedToc("Appendix", options);
}

export function footnote(...runs: Array<TextRun | HyperlinkRun | FieldRun | string>): FootnoteRun {
  return {
    type: "footnote",
    paragraphs: [paragraph(...runs)],
  };
}

export function cell(...content: Array<Paragraph | Inline | string>): TableCell {
  if (content.length === 0) {
    return { paragraphs: [paragraph("")] };
  }

  if (content.every(isParagraph)) {
    return { paragraphs: content };
  }

  return { paragraphs: [paragraph(...content.filter(isInlineContent))] };
}

export function row(...cells: TableCell[]): TableRow {
  return { cells };
}

export function table(rows: readonly TableRow[], options?: TableOptions): TableBlock {
  return {
    type: "table",
    rows,
    ...(options?.widthPercent !== undefined ? { widthPercent: options.widthPercent } : {}),
    ...(options?.alignment ? { alignment: options.alignment } : {}),
    ...(options?.rtl !== undefined ? { rtl: options.rtl } : {}),
  };
}

function createParagraph(kind: ParagraphKind, runs: Array<Inline | string>): Paragraph {
  return {
    kind,
    runs: runs.map(normalizeInline),
  };
}

function normalizeInline(run: Inline | string): Inline {
  return typeof run === "string" ? { text: run } : run;
}

function isParagraph(value: Paragraph | Inline | string): value is Paragraph {
  return typeof value === "object" && value !== null && "runs" in value;
}

function isInlineContent(value: Paragraph | Inline | string): value is Inline | string {
  return !isParagraph(value);
}
