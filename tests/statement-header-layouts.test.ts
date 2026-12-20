import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import fontkit from "@pdf-lib/fontkit";
import { PDFDict, PDFDocument, PDFName, StandardFonts, rgb } from "pdf-lib";
import { collectPdfText } from "../app/lib/document-text";
import { initialProfile, initialStatementSettings } from "../app/lib/sample-statement";
import { fieldReplacement, findManualFields, profileFromFields, type FieldEdit, type StatementField } from "../app/lib/statement-fields";
import { exportUploadedStatement, planUploadedStatement } from "../app/lib/uploaded-statement-export";
import { inspectUploadedStatement } from "../app/lib/uploaded-statement-source";
import { indexWordText } from "../app/lib/word-text";

const require = createRequire(import.meta.url);
const mammoth = dirname(require.resolve("mammoth/package.json"));
Object.assign(globalThis, require(require.resolve("@xmldom/xmldom", { paths: [mammoth] })));
const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
const types = "http://schemas.openxmlformats.org/package/2006/content-types";
const reporting = { date: "2026-03-06", time: "12:13:14", timezone: "GMT" };
const styles = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:i/><w:sz w:val="20"/></w:rPr>';
const escape = (value: string) => value.replace(/&/g, "&amp;").replace(/</g, "&lt;");
const p = (value: string, styled = false) => `<w:p><w:r>${styled ? styles : ""}<w:t xml:space="preserve">${escape(value)}</w:t></w:r></w:p>`;
const table = (...rows: string[][]) => `<w:tbl><w:tblPr><w:tblW w:w="4200" w:type="dxa"/></w:tblPr>
  <w:tblGrid><w:gridCol w:w="2100"/><w:gridCol w:w="2100"/></w:tblGrid>${rows.map((row) =>
    `<w:tr>${row.map((value) => `<w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/></w:tcPr>${p(value)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

type Fixture = {
  style: string; lines: string[][]; body?: string; fields: Partial<Record<StatementField, string>>; edits?: Partial<Record<StatementField, string>>;
};
const fixtures: Fixture[] = [
  {
    style: "CalBank",
    lines: [["Account Name: CEDAR DEMO TRADING"], ["Account No. : 0010000000101"], ["Address: UNNUMBERED RESIDENCE AT ACCRA"],
      ["Branch name: MADINA ESTATE"], ["Account Class: STUDENT ACCOUNT"], ["Generated on 04-Mar-2026 14:57:15 GMT"],
      ["Statement Period: 01-Feb-2026 to 28-Feb-2026"]],
    fields: { holder: "CEDAR DEMO TRADING", street: "UNNUMBERED RESIDENCE AT ACCRA", accountNumber: "0010000000101",
      branch: "MADINA ESTATE", accountType: "STUDENT ACCOUNT", period: "01-Feb-2026 to 28-Feb-2026" },
    edits: { street: "42 DEMO AVENUE\nTEMA" },
  },
  {
    style: "OmniBSIC",
    lines: [["Customer"], ["Name:", "AMBER DEMO TRADING"], ["Account"], ["Number:", "0010000000202"],
      ["Address:"], ["GE-190-9999/ AGBOGBA, BEHIND FITTING"], ["SHOP"],
      ["Report time:", "04-Mar-2026 14:57:15 GMT"], ["Statement from:", "01-Feb-2026"], ["Period To :", "28-Feb-2026"]],
    body: p("Customer") + table(["Name:", "AMBER DEMO TRADING"]) + p("Account") + table(["Number:", "0010000000202"])
      + ["Address:", "GE-190-9999/ AGBOGBA, BEHIND FITTING", "SHOP", "Report time: 04-Mar-2026 14:57:15 GMT",
        "Statement from: 01-Feb-2026", "Period To : 28-Feb-2026"].map((value) => p(value)).join(""),
    fields: { holder: "AMBER DEMO TRADING", street: "GE-190-9999/ AGBOGBA, BEHIND FITTING\nSHOP", accountNumber: "0010000000202",
      reporting: "04-Mar-2026 14:57:15 GMT", periodStart: "01-Feb-2026", periodEnd: "28-Feb-2026" },
    edits: { street: "42 DEMO ROAD\nEAST RIDGE" },
  },
  {
    style: "GCB",
    lines: [["DEMO AKUA MENSAH"], ["P O BOX XX100 ACCRA, TESANO"], ["ACCRA, 055 000 0000"],
      ["E: demo@example.test"], ["M: 024 000 0000"], ["Customer No. : 000000303"], ["Branch : TESANO"],
      ["Product : STANDARD SAVINGS"], ["Account No:", "0010000000303"], ["Date : Wed Mar 04 14:57:15 GMT 2026"]],
    fields: { holder: "DEMO AKUA MENSAH", street: "P O BOX XX100 ACCRA, TESANO\nACCRA", phone: "055 000 0000", email: "demo@example.test",
      customerNumber: "000000303", branch: "TESANO", accountType: "STANDARD SAVINGS", accountNumber: "0010000000303",
      reporting: "Wed Mar 04 14:57:15 GMT 2026" },
    edits: { street: "12 SAMPLE AVENUE", reporting: "Fri Mar 06 12:13:14 GMT 2026" },
  },
  {
    style: "Stanbic",
    lines: [["Name of account:"], ["DEMO ISAAC"], ["KWAME AGYEMAN"], ["N/A"], ["GHANA"],
      ["Account Number:", "0010000000404"], ["Account Type: CURRENT ACCOUNT INDIVIDUALS_LCY"],
      ["Branch address:"], ["GULF HOUSE, 5TH FLOOR, TETTEH QUARSHIE INTERC"], ["P.O. BOX CT 9999"], ["ACCRA"], ["GHANA"],
      ["Branch: ACCRA MALL BRANCH"], ["Period From: 01-Feb-2026  Period To: 28-Feb-2026"]],
    fields: { holder: "DEMO ISAAC\nKWAME AGYEMAN", accountNumber: "0010000000404", accountType: "CURRENT ACCOUNT INDIVIDUALS_LCY",
      branchAddress: "GULF HOUSE, 5TH FLOOR, TETTEH QUARSHIE INTERC\nP.O. BOX CT 9999\nACCRA\nGHANA", branch: "ACCRA MALL BRANCH",
      periodStart: "01-Feb-2026", periodEnd: "28-Feb-2026" },
    edits: { branchAddress: "DEMO HOUSE, 3RD FLOOR\n21 DEMO ROAD\nTEMA\nGHANA" },
  },
];

function verifyFields(fixture: Fixture, fields: Awaited<ReturnType<typeof inspectUploadedStatement>>["fields"]) {
  for (const [field, original] of Object.entries(fixture.fields)) {
    assert.ok(fields.some((entry) => entry.field === field && entry.original === original), `${field}: ${original}\n${JSON.stringify(fields.map((entry) => [entry.field, entry.original]))}`);
  }
}

function prepare(source: Awaited<ReturnType<typeof inspectUploadedStatement>>, fixture: Fixture) {
  const edits: Record<string, FieldEdit> = {};
  const manual = findManualFields(source.blocks, "CUSTOM LABEL VALUE", source.fields);
  assert.ok(manual.length);
  assert.equal(findManualFields(source.blocks, source.fields.find(({ field }) => field === "accountNumber")!.original, source.fields).length, 0);
  assert.equal(findManualFields(source.blocks, "SAMPLE", source.fields).length, 0);
  source.fields.push(...manual);
  for (const field of source.fields) {
    const value = field.field === "holder" ? "RIVER DEMO PARTNERS" : field.field === "accountNumber" ? "0099999999999"
      : field.field === "manual" ? "EDITED CUSTOM VALUE" : fixture.edits?.[field.field];
    if (value) edits[field.id] = { approved: true, value };
  }
  return planUploadedStatement(source, edits, initialProfile, reporting, initialStatementSettings, null);
}

async function syntheticWord(fixture: Fixture) {
  const zip = new JSZip();
  const account = fixture.fields.accountNumber!;
  const body = fixture.body ?? fixture.lines.map((line) => line.length === 1 ? p(line[0], line[0].startsWith("DEMO") || line[0].startsWith("KWAME")) : table(line)).join("");
  zip.file("[Content_Types].xml", `<Types xmlns="${types}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`);
  zip.file("_rels/.rels", `<Relationships xmlns="${packageRel}"><Relationship Id="main" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `<Relationships xmlns="${packageRel}"><Relationship Id="h" Type="${rel}/header" Target="header1.xml"/></Relationships>`);
  zip.file("word/document.xml", `<w:document xmlns:w="${word}" xmlns:r="${rel}"><w:body>${body}${p("CUSTOM LABEL VALUE")}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${p("Keep this second page.")}
    <w:sectPr><w:headerReference w:type="default" r:id="h"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`);
  zip.file("word/header1.xml", `<w:hdr xmlns:w="${word}">${p(`Account No.: ${account}`, true)}</w:hdr>`);
  return new File([await zip.generateAsync({ type: "arraybuffer" })], `${fixture.style}.docx`);
}

for (const fixture of fixtures) {
  test(`${fixture.style}: detects and replaces Word header fields in their existing runs and cells`, async () => {
    const input = await syntheticWord(fixture);
    const source = await inspectUploadedStatement(input);
    verifyFields(fixture, source.fields);
    const result = await exportUploadedStatement(prepare(source, fixture));
    const zip = await JSZip.loadAsync(await result.blob.arrayBuffer());
    const xml = await zip.file("word/document.xml")!.async("string");
    const header = await zip.file("word/header1.xml")!.async("string");
    const body = indexWordText(xml).text;
    assert.match(body, /RIVER DEMO PARTNERS/);
    assert.match(body, /EDITED CUSTOM VALUE/);
    assert.match(body, /Keep this second page/);
    assert.ok(!body.includes(fixture.fields.accountNumber!));
    assert.match(header, /0099999999999/);
    assert.match(header, /w:rFonts[^>]+Times New Roman/);
    assert.match(header, /<w:b\/>/);
    assert.match(header, /<w:i\/>/);
    if (fixture.style === "Stanbic") {
      assert.doesNotMatch(body, /KWAME AGYEMAN/);
      assert.match(body, /RIVER DEMO PARTNERS\nN\/A\nGHANA/);
      assert.match(body, /DEMO HOUSE, 3RD FLOOR\n21 DEMO ROAD\nTEMA\nGHANA/);
      assert.match(body, /ACCRA MALL BRANCH/);
    }
    if (fixture.style === "CalBank") assert.match(body, /42 DEMO AVENUE\nTEMA/);
    if (fixture.style === "GCB") assert.match(body, /055 000 0000/);
    assert.match(await zip.file(/^word\/dateshift-sample-footer/)[0].async("string"), />SAMPLE</);
    if (process.env.DATESHIFT_FIELDS_QA) {
      await writeFile(join(process.env.DATESHIFT_FIELDS_QA, input.name), Buffer.from(await input.arrayBuffer()));
      await writeFile(join(process.env.DATESHIFT_FIELDS_QA, result.fileName), Buffer.from(await result.blob.arrayBuffer()));
    }
  });

  test(`${fixture.style}: detects PDF fields by layout and preserves repeated-page replacements and SAMPLE`, async () => {
    Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
    const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const pdf = await PDFDocument.create();
    const normal = await pdf.embedFont(StandardFonts.TimesRoman);
    pdf.registerFontkit(fontkit);
    const bold = fixture.style === "CalBank"
      ? await pdf.embedFont(await readFile(join(pdfRoot, "standard_fonts", "LiberationSans-BoldItalic.ttf")))
      : await pdf.embedFont(StandardFonts.TimesRomanBoldItalic);
    for (let pageNumber = 0; pageNumber < 2; pageNumber++) {
      const page = pdf.addPage([612, 792]);
      const draw = (text: string, x: number, y: number, prominent = false) =>
        page.drawText(text, { x, y, size: 10, font: prominent ? bold : normal, color: rgb(.12, .18, .23) });
      draw(pageNumber ? fixture.fields.accountNumber! : `${fixture.style} TEST TEMPLATE`, 54, 761, true);
      if (!pageNumber) fixture.lines.forEach((line, i) => line.forEach((text, j) =>
        draw(text, 54 + 145 * j, 720 - i * 17 - (fixture.style === "CalBank" && i > 2 ? 18 : 0), i <= 2)));
      draw("CUSTOM LABEL VALUE", 360, 570);
      draw("Untouched artwork", 360, 549);
    }
    const bytes = Uint8Array.from(await pdf.save());
    const open = (bytes: Uint8Array<ArrayBuffer>) => getDocument({ data: bytes, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep, fontExtraProperties: true });
    const task = open(bytes.slice());
    try {
      const doc = await task.promise;
      const source = await inspectUploadedStatement(new File([bytes.buffer], `${fixture.style}.pdf`), await collectPdfText(doc));
      verifyFields(fixture, source.fields);
      assert.ok(source.fields.some(({ field, page }) => field === "accountNumber" && page === 2));
      if (fixture.style === "GCB") {
        assert.equal(fieldReplacement(source.fields.find(({ field }) => field === "reporting")!, initialProfile, reporting), "Fri Mar 06 12:13:14 GMT 2026");
        assert.equal(profileFromFields(source.fields, initialProfile).reporting?.date, "2026-03-04");
      }
      const result = await exportUploadedStatement(prepare(source, fixture), doc);
      if (fixture.style === "CalBank") {
        const resultPdf = await PDFDocument.load(await result.blob.arrayBuffer());
        assert.ok(resultPdf.context.enumerateIndirectObjects().some(([, object]) => object instanceof PDFDict
          && /LiberationSans.*BoldItalic/i.test(object.get(PDFName.of("FontName"))?.toString() ?? "")), "source font is still embedded in the updated PDF");
      }
      const exported = open(new Uint8Array(await result.blob.arrayBuffer()));
      try {
        const updated = await exported.promise;
        assert.equal(updated.numPages, 2);
        for (let index = 1; index <= 2; index++) {
          const page = await updated.getPage(index);
          const content = await page.getTextContent();
          const text = content.items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
          assert.match(text, /0099999999999/);
          assert.match(text, /EDITED CUSTOM VALUE/);
          assert.match(text, /Untouched artwork/);
          assert.match(text, /SAMPLE/);
          assert.ok(!text.includes(fixture.fields.accountNumber!));
          if (index === 1) {
            assert.match(text.replace(/\s+/g, ""), /RIVERDEMOPARTNERS/);
            if (fixture.style === "CalBank") {
              const firstLine = content.items.find((item) => "str" in item && item.str === "42 DEMO AVENUE");
              const secondLine = content.items.find((item) => "str" in item && item.str === "TEMA");
              assert.ok(firstLine && "transform" in firstLine && secondLine && "transform" in secondLine);
              assert.equal(firstLine.transform[4], secondLine.transform[4]);
              assert.ok(firstLine.transform[5] > secondLine.transform[5]);
            }
            if (fixture.style === "GCB") assert.match(text, /055 000 0000/);
            if (fixture.style === "Stanbic") {
              assert.doesNotMatch(text, /KWAME AGYEMAN/);
              assert.match(text, /N\/A/);
              assert.match(text, /DEMO HOUSE, 3RD FLOOR/);
            }
          }
        }
      } finally {
        await exported.destroy();
      }
      if (process.env.DATESHIFT_FIELDS_QA) {
        await writeFile(join(process.env.DATESHIFT_FIELDS_QA, `${fixture.style}.pdf`), bytes);
        await writeFile(join(process.env.DATESHIFT_FIELDS_QA, result.fileName), Buffer.from(await result.blob.arrayBuffer()));
      }
    } finally {
      await task.destroy();
    }
  });
}
