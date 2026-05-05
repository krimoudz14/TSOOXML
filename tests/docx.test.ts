import assert from "node:assert/strict";
import test from "node:test";

import JSZip from "jszip";

import {
  bulletItem,
  cell,
  createDocx,
  footnote,
  heading1,
  heading2,
  hyperlink,
  numberedItem,
  pageNumber,
  paragraph,
  row,
  table,
  tableOfAppendices,
  tableOfFigures,
  tableOfTables,
  text,
  toc,
  totalPages,
} from "../src/index.js";

test("createDocx emits the required minimal package parts", async () => {
  const buffer = await createDocx({
    title: "Test Document",
    creator: "Test Runner",
    paragraphs: [
      heading1("Hello"),
      paragraph("Generated ", text("from tests", { italic: true })),
    ],
  });

  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.keys(zip.files).sort();

  assert.deepEqual(entries, [
    "[Content_Types].xml",
    "_rels/",
    "_rels/.rels",
    "docProps/",
    "docProps/app.xml",
    "docProps/core.xml",
    "word/",
    "word/_rels/",
    "word/_rels/document.xml.rels",
    "word/document.xml",
    "word/settings.xml",
    "word/styles.xml",
  ]);

  const documentXml = await zip.file("word/document.xml")?.async("string");
  const coreXml = await zip.file("docProps/core.xml")?.async("string");

  assert.ok(documentXml);
  assert.ok(coreXml);
  assert.match(documentXml, /<w:document/);
  assert.match(documentXml, /Hello/);
  assert.match(documentXml, /Generated /);
  assert.match(coreXml, /Test Document/);
});

test("rich documents include numbering, tables, header and footer parts, hyperlinks, toc, and rtl markup", async () => {
  const buffer = await createDocx({
    title: "Rich Document",
    creator: "Test Runner",
    layout: {
      orientation: "landscape",
    },
    header: {
      blocks: [paragraph("Header text")],
    },
    footer: {
      blocks: [paragraph("Page ", pageNumber(), " / ", totalPages())],
    },
    blocks: [
      toc({ title: "Contents", levels: "1-2" }),
      heading1("Overview"),
      paragraph(
        "See ",
        hyperlink("documentation", "https://example.com/docs"),
        " for more details.",
      ),
      bulletItem("Bullet item"),
      numberedItem("Numbered item"),
      {
        runs: [{ text: "فقرة عربية" }],
        rtl: true,
        alignment: "right",
      },
      table(
        [
          row(cell("Feature"), cell("Status")),
          row(cell("Tables"), cell("Supported")),
        ],
        { widthPercent: 100, alignment: "center", rtl: true },
      ),
    ],
  });

  const zip = await JSZip.loadAsync(buffer);

  const contentTypesXml = await zip.file("[Content_Types].xml")?.async("string");
  const documentXml = await zip.file("word/document.xml")?.async("string");
  const footerXml = await zip.file("word/footer1.xml")?.async("string");
  const relationshipsXml = await zip.file("word/_rels/document.xml.rels")?.async("string");
  const numberingXml = await zip.file("word/numbering.xml")?.async("string");
  const stylesXml = await zip.file("word/styles.xml")?.async("string");

  assert.ok(contentTypesXml);
  assert.ok(documentXml);
  assert.ok(footerXml);
  assert.ok(relationshipsXml);
  assert.ok(numberingXml);
  assert.ok(stylesXml);

  assert.match(contentTypesXml, /word\/settings\.xml/);
  assert.match(contentTypesXml, /word\/numbering\.xml/);
  assert.match(contentTypesXml, /word\/header1\.xml/);
  assert.match(contentTypesXml, /word\/footer1\.xml/);

  assert.match(documentXml, /TOC/);
  assert.match(documentXml, /w:hyperlink/);
  assert.match(documentXml, /w:numPr/);
  assert.match(documentXml, /w:bidi/);
  assert.match(documentXml, /w:jc w:val="left"/);
  assert.match(documentXml, /w:tbl/);
  assert.match(documentXml, /w:bidiVisual/);
  assert.match(documentXml, /w:headerReference/);
  assert.match(documentXml, /w:footerReference/);
  assert.match(documentXml, /w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/);

  assert.match(footerXml, /PAGE/);
  assert.match(footerXml, /NUMPAGES/);

  assert.match(relationshipsXml, /relationships\/header/);
  assert.match(relationshipsXml, /relationships\/footer/);
  assert.match(relationshipsXml, /relationships\/numbering/);
  assert.match(relationshipsXml, /relationships\/settings/);
  assert.match(relationshipsXml, /Target="https:\/\/example\.com\/docs"/);
  assert.match(relationshipsXml, /TargetMode="External"/);

  assert.match(numberingXml, /w:numbering/);
  assert.match(stylesXml, /w:styleId="Hyperlink"/);
  assert.match(stylesXml, /w:styleId="Title"/);
  assert.match(stylesXml, /w:styleId="Subtitle"/);
});

test("multi-section documents emit per-section headers, page numbering formats, and footnotes", async () => {
  const buffer = await createDocx({
    title: "Sectioned Document",
    creator: "Test Runner",
    sections: [
      {
        rtl: true,
        pageNumbering: { format: "arabicAbjad", start: 1 },
        restartFootnotesEachPage: true,
        header: {
          blocks: [
            {
              runs: [{ text: "قسم تمهيدي" }],
              rtl: true,
              alignment: "right",
            },
          ],
        },
        footer: {
          blocks: [
            {
              runs: [{ text: "الصفحة " }, pageNumber()],
              rtl: true,
              alignment: "right",
            },
          ],
        },
        blocks: [
          heading1("تمهيد"),
          {
            runs: [
              { text: "نص تجريبي" },
              footnote("حاشية اختبارية"),
            ],
            rtl: true,
            alignment: "justify",
          },
        ],
      },
      {
        rtl: true,
        pageNumbering: { format: "decimal", start: 1 },
        restartFootnotesEachPage: true,
        header: {
          blocks: [
            {
              runs: [{ text: "الفصل الأول" }],
              rtl: true,
              alignment: "right",
            },
          ],
        },
        footer: {
          blocks: [
            {
              runs: [{ text: "الصفحة " }, pageNumber()],
              rtl: true,
              alignment: "right",
            },
          ],
        },
        blocks: [heading2("مبحث"), paragraph("متن الفصل.")],
      },
    ],
  });

  const zip = await JSZip.loadAsync(buffer);

  const contentTypesXml = await zip.file("[Content_Types].xml")?.async("string");
  const documentXml = await zip.file("word/document.xml")?.async("string");
  const settingsXml = await zip.file("word/settings.xml")?.async("string");
  const footnotesXml = await zip.file("word/footnotes.xml")?.async("string");
  const relationshipsXml = await zip.file("word/_rels/document.xml.rels")?.async("string");

  assert.ok(contentTypesXml);
  assert.ok(documentXml);
  assert.ok(settingsXml);
  assert.ok(footnotesXml);
  assert.ok(relationshipsXml);

  assert.match(contentTypesXml, /word\/header1\.xml/);
  assert.match(contentTypesXml, /word\/header2\.xml/);
  assert.match(contentTypesXml, /word\/footer1\.xml/);
  assert.match(contentTypesXml, /word\/footer2\.xml/);
  assert.match(contentTypesXml, /word\/footnotes\.xml/);

  assert.match(documentXml, /w:headerReference/);
  assert.match(documentXml, /w:footerReference/);
  assert.match(documentXml, /w:pgNumType w:fmt="arabicAbjad" w:start="1"/);
  assert.match(documentXml, /w:pgNumType w:fmt="decimal" w:start="1"/);
  assert.match(documentXml, /w:footnotePr/);
  assert.match(documentXml, /w:footnoteReference w:id="2"/);
  assert.match(documentXml, /w:type w:val="nextPage"/);

  assert.match(settingsXml, /w:footnotePr/);
  assert.match(settingsXml, /w:footnote w:id="0"/);
  assert.match(settingsXml, /w:footnote w:id="1"/);

  assert.match(footnotesXml, /w:type="separator" w:id="0"/);
  assert.match(footnotesXml, /w:type="continuationSeparator" w:id="1"/);
  assert.match(footnotesXml, /حاشية اختبارية/);
  assert.match(footnotesXml, /w:footnoteRef/);

  assert.match(relationshipsXml, /relationships\/header/);
  assert.match(relationshipsXml, /relationships\/footer/);
  assert.match(relationshipsXml, /relationships\/footnotes/);
});

test("caption-based TOC helpers emit Word \\c-filtered field instructions", async () => {
  const buffer = await createDocx({
    title: "Lists Document",
    creator: "Test Runner",
    blocks: [
      tableOfTables({ title: "List of Tables", captionLabel: "Table" }),
      tableOfFigures({ title: "List of Figures" }),
      tableOfAppendices({
        title: "قائمة الملاحق",
        captionLabel: "ملحق",
        rtl: true,
        alignment: "right",
      }),
    ],
  });

  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file("word/document.xml")?.async("string");

  assert.ok(documentXml);
  assert.match(documentXml, /TOC \\h \\z \\c "Table"/);
  assert.match(documentXml, /TOC \\h \\z \\c "Figure"/);
  assert.match(documentXml, /TOC \\h \\z \\c "ملحق"/);
  assert.match(documentXml, /List of Tables/);
  assert.match(documentXml, /List of Figures/);
  assert.match(documentXml, /قائمة الملاحق/);
  assert.doesNotMatch(documentXml, /TOC \\o "1-3"/);
});
