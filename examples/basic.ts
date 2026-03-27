import { resolve } from "node:path";

import { heading1, heading2, paragraph, text, writeDocx } from "../src/index.js";

const outputPath = resolve(process.cwd(), "output", "basic.docx");

await writeDocx(
  {
    title: "Basic DOCX Example",
    creator: "Codex",
    subject: "Programmatic DOCX generation",
    description: "A small DOCX file generated from TypeScript using OPC and WordprocessingML.",
    paragraphs: [
      heading1("TSOOXML DOCX"),
      paragraph(
        "This document was generated from TypeScript using a minimal Open Packaging Conventions ",
        text("and", { bold: true }),
        " WordprocessingML implementation.",
      ),
      heading2("Scope"),
      paragraph(
        "The current generator focuses on practical .docx output for Word documents only.",
      ),
      paragraph(
        text("Next steps", { bold: true }),
        ": tables, numbering, images, hyperlinks, and section controls.",
      ),
    ],
  },
  outputPath,
);

console.log(`Wrote ${outputPath}`);
