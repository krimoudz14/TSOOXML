import { resolve } from "node:path";

import {
  bulletItem,
  cell,
  heading1,
  heading2,
  hyperlink,
  numberedItem,
  pageBreak,
  pageNumber,
  paragraph,
  row,
  subtitle,
  table,
  text,
  title,
  toc,
  totalPages,
  writeDocx,
} from "../src/index.js";

const outputPath = resolve(process.cwd(), "output", "showcase.docx");

await writeDocx(
  {
    title: "TSOOXML Showcase",
    creator: "Codex",
    subject: "Feature demonstration",
    description: "A richer DOCX document demonstrating the Word-oriented features in the generator.",
    layout: {
      margins: {
        top: 1080,
        right: 1080,
        bottom: 1080,
        left: 1080,
      },
    },
    header: {
      blocks: [
        paragraph(
          text("TSOOXML DOCX Showcase", {
            bold: true,
            color: "1F4E78",
          }),
        ),
      ],
    },
    footer: {
      blocks: [
        paragraph(
          text("Page "),
          pageNumber(),
          text(" of "),
          totalPages(),
        ),
      ],
    },
    blocks: [
      title("TSOOXML DOCX Showcase"),
      subtitle("Tables, lists, hyperlinks, bookmarks, TOC, RTL, headers, footers, and fields"),
      toc({ title: "Contents", levels: "1-2" }),
      pageBreak(),
      {
        kind: "heading1",
        bookmark: "overview",
        runs: [{ text: "Overview" }],
      },
      paragraph(
        "This file is generated from TypeScript using a small OOXML package builder. ",
        hyperlink("Project link", "https://example.com/project"),
        ".",
      ),
      heading2("Supported Building Blocks"),
      bulletItem("Paragraphs with inline formatting"),
      bulletItem("Title, subtitle, and heading styles"),
      bulletItem("Bulleted and numbered lists"),
      bulletItem("Tables with shaded header rows"),
      bulletItem("Headers, footers, and page fields"),
      bulletItem("Bookmarks, hyperlinks, RTL, and alignment"),
      heading2("Numbered Steps"),
      numberedItem("Create the package parts."),
      numberedItem("Write WordprocessingML document content."),
      numberedItem("Zip the package into a valid .docx file."),
      heading2("Alignment and RTL"),
      {
        runs: [{ text: "This paragraph is aligned to the right." }],
        alignment: "right",
      },
      {
        runs: [{ text: "هذا سطر عربي بمحاذاة إلى اليمين ودعم اتجاه النص." }],
        alignment: "right",
        rtl: true,
      },
      heading2("Feature Table"),
      table(
        [
          row(
            cell({
              kind: "paragraph",
              runs: [text("Feature", { bold: true })],
            }),
            cell({
              kind: "paragraph",
              runs: [text("Status", { bold: true })],
            }),
            cell({
              kind: "paragraph",
              runs: [text("Notes", { bold: true })],
            }),
          ),
          row(
            cell("Paragraph formatting"),
            cell("Implemented"),
            cell("Bold, italic, underline, strike, color, highlight, size, fonts"),
          ),
          row(
            cell("Layout"),
            cell("Implemented"),
            cell("Alignment, spacing, indents, margins, orientation"),
          ),
          row(
            cell("References"),
            cell("Partial"),
            cell("TOC field is emitted and updates in Word"),
          ),
        ],
        { widthPercent: 100, alignment: "center" },
      ),
    ],
  },
  outputPath,
);

console.log(`Wrote ${outputPath}`);
