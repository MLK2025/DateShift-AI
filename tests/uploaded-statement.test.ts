import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import { PDFDocument, rgb, StandardFonts } from "pdf-lib";
import { collectPdfText } from "../app/lib/document-text";
import { ghCatalog } from "../app/lib/ghana-descriptions";
import { indexLedgerXml } from "../app/lib/ledger-docx";
import { initialProfile, initialStatementSettings, prepareSampleStatement } from "../app/lib/sample-statement";
import { detectStatementFields, profileFromFields, type TextBlock } from "../app/lib/statement-fields";
import { exportUploadedStatement, planUploadedStatement } from "../app/lib/uploaded-statement-export";
import { inspectUploadedStatement } from "../app/lib/uploaded-statement-source";
import { indexWordText } from "../app/lib/word-text";

const require = createRequire(import.meta.url);
const root = dirname(require.resolve("mammoth/package.json"));
Object.assign(globalThis, require(require.resolve("@xmldom/xmldom", { paths: [root] })));
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
const types = "http://schemas.openxmlformats.org/package/2006/content-types";
const reporting = { date: "2026-02-01", time: "18:17:09", timezone: "GMT" };
const qaDirectory = process.env.DATESHIFT_UPLOAD_QA;

async function saveQaFiles(source: File, output: Blob, name: string) {
  if (!qaDirectory) return;
  await Promise.all([
    writeFile(join(qaDirectory, `source.${name}`), Buffer.from(await source.arrayBuffer())),
    writeFile(join(qaDirectory, `updated.${name}`), Buffer.from(await output.arrayBuffer())),
  ]);
}

test("finds split and punctuation-tolerant labels and keeps ambiguous holder suggestions reviewable", () => {
  const data = [
    ["Account Summary", "r0"], ["DEMO HOLDER", "r1"],
    ["Account", "r2"], ["No .", "r2"], ["AB 2345-669", "r2"],
    ["BRANCH NAME ： Accra Central", "r3"], ["Product: PURE SAVE", "r4"],
    ["Customer Name: Demo Trading ; Account No.: AB 2345-669", "r5"],
    ["Date: Wed Mar 04 15:57:15 GMT 2026", "r6"], ["Date: 04-03-2026", "r7"],
    ["Report time", "r8"], ["18:17:09", "r8"],
  ];
  let start = 0;
  const blocks = data.map(([text, row]): TextBlock => {
    const block = { part: "word", location: "Word body", start, text, row };
    start += text.length + 1;
    return block;
  });
  const fields = detectStatementFields(blocks);
  assert.ok(fields.some((field) => field.original === "DEMO HOLDER" && field.inferred));
  assert.deepEqual(fields.filter((field) => field.field === "accountNumber").map((field) => field.original), ["AB 2345-669", "AB 2345-669"]);
  assert.equal(fields.find((field) => field.field === "branch")?.original, "Accra Central");
  assert.equal(fields.find((field) => field.field === "holder" && !field.inferred)?.original, "Demo Trading");
  assert.equal(fields.find((field) => field.field === "accountType")?.original, "PURE SAVE");
  assert.equal(fields.filter((field) => field.field === "reporting").length, 2);
  assert.deepEqual(profileFromFields(fields, initialProfile).reporting, { date: "2026-03-04", time: "15:57:15", timezone: "GMT" });
});

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (rows: string[][]) => `<w:tbl>${rows.map((row) => `<w:tr>${row.map((cell) => `<w:tc>${paragraph(cell)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

async function sourceWord() {
  const zip = new JSZip();
  const totals = table([["Currency", "GHS"], ["Opening balance", "10.00"], ["Closing balance", "31.00"], ["Total debits", "4.00"], ["Total credits", "25.00"]]);
  const rows = table([["Date", "Time", "Description", "Reference", "Debit", "Credit", "Balance"],
    ["31-Jan-2026", "10:22", "GEN STFF SAL", "PAY1", "", "25.00", "35.00"], ["31-Jan-2026", "11:22", "ATM CASH", "DEB1", "4.00", "", "31.00"]]);
  zip.file("[Content_Types].xml", `<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    <Override PartName="/word/account-meta.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
    <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`);
  zip.file("_rels/.rels", `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `<Relationships xmlns="${rels}"><Relationship Id="rId9" Type="${office}/header" Target="account-meta.xml"/><Relationship Id="rId10" Type="${office}/footer" Target="footer1.xml"/></Relationships>`);
  zip.file("word/document.xml", `<w:document xmlns:w="${word}" xmlns:r="${office}"><w:body>${table([["Account", "No.", "AC 9022AA"], ["Branch", "Old Branch"]])}
    ${paragraph("Customer Name: Original Holder")}${totals}${rows}<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>
      <w:footerReference w:type="default" r:id="rId10"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1000" w:right="1000" w:header="480" w:footer="430"/></w:sectPr></w:body></w:document>`);
  zip.file("word/account-meta.xml", `<w:hdr xmlns:w="${word}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">Account Name: </w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Georgia"/><w:b/><w:i/><w:sz w:val="24"/></w:rPr><w:t>Original </w:t></w:r>
    <w:r><w:rPr><w:b/></w:rPr><w:t>Holder</w:t></w:r></w:p>${paragraph("Product: STANDARD SAVINGS")}</w:hdr>`);
  zip.file("word/footer1.xml", `<w:ftr xmlns:w="${word}">${paragraph("Report time: 2026-02-01 08:30:00 GMT")}</w:ftr>`);
  return new File([await zip.generateAsync({ type: "arraybuffer" })], "ledger.docx");
}

test("updates approved Word body, header and footer fields with exact ledger rows in the same copy", async () => {
  const source = await inspectUploadedStatement(await sourceWord());
  assert.equal(source.ledger?.rows.length, 2);
  assert.equal(source.fields.filter((field) => field.field === "holder").length, 2);
  const profile = { ...initialProfile, holder: "Replacement Holder", branch: "New Branch", accountNumber: "QA 1234BB" };
  const settings = { ...initialStatementSettings, salaryMode: "total" as const, salaryTotal: "40.01", debit: "5.00", closing: "45.01", shiftMonths: "1" };
  const snapshot = prepareSampleStatement({
    ...source.ledger!, profile, reporting, settings, edits: { "uploaded-1": { locked: true, amount: "5.00", time: "10:10:07" } },
    descriptions: { templates: ghCatalog, excluded: [], company: "Demo", batch: 1 },
  });
  const edits = Object.fromEntries(source.fields.filter(({ field, part }) =>
    ["branch", "accountNumber", "reporting"].includes(field) || (field === "holder" && part !== "word/document.xml"))
    .map(({ id }) => [id, { approved: true }]));
  const result = await exportUploadedStatement(planUploadedStatement(source, edits, profile, reporting, settings, snapshot));
  const output = await JSZip.loadAsync(await result.blob.arrayBuffer());
  const xml = await output.file("word/document.xml")!.async("string");
  const header = await output.file("word/account-meta.xml")!.async("string");
  const footer = await output.file("word/footer1.xml")!.async("string");
  assert.match(xml, /Original Holder/);
  assert.match(xml, /QA 1234BB/);
  assert.match(xml, /New Branch/);
  assert.match(xml, /28-Feb-2026/);
  assert.match(xml, /10:10:07/);
  assert.match(header, /w:rFonts w:ascii="Georgia"/);
  assert.match(header, /w:b.*w:i.*w:sz w:val="24"/);
  assert.match(indexWordText(header).text, /Replacement Holder/);
  assert.match(header, /STANDARD SAVINGS/);
  assert.match(footer, /2026-03-01 18:17:09 GMT/);
  assert.match(footer, />SAMPLE</);
  const finalLedger = indexLedgerXml(xml).ledger;
  assert.deepEqual(finalLedger.transactions.map(({ debit, credit, balance }) => [debit, credit, balance]), snapshot.rows.map(({ debit, credit, balance }) => [debit, credit, balance]));
  assert.deepEqual(finalLedger.transactions.map(({ description }) => description), snapshot.rows.map(({ description }) => description));
  await saveQaFiles(source.file, result.blob, "docx");
});

test("a Word document without a transaction table still exports approved field and date edits", async () => {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<Types xmlns="${types}"/>`);
  zip.file("word/document.xml", `<w:document xmlns:w="${word}"><w:body>
    ${paragraph("Customer Name: Demo Holder")}${paragraph("Account Class: STUDENT ACCOUNT")}${paragraph("Valid through 31-Jan-2026")}
    <w:sectPr/></w:body></w:document>`);
  const source = await inspectUploadedStatement(new File([await zip.generateAsync({ type: "arraybuffer" })], "letter.docx"));
  assert.equal(source.ledger, null);
  const edit = source.fields.find(({ field }) => field === "accountType")!;
  const plan = planUploadedStatement(source, { [edit.id]: { approved: true, value: "STANDARD SAVINGS" } },
    initialProfile, reporting, { ...initialStatementSettings, shiftMonths: "1" }, null);
  const { blob } = await exportUploadedStatement(plan);
  const output = await JSZip.loadAsync(await blob.arrayBuffer());
  const text = indexWordText(await output.file("word/document.xml")!.async("string")).text;
  assert.match(text, /Customer Name: Demo Holder/);
  assert.match(text, /Account Class: STANDARD SAVINGS/);
  assert.match(text, /Valid through 28-Feb-2026/);
  assert.match(await output.file(/^word\/dateshift-sample-footer\d+\.xml$/)[0].async("string"), />SAMPLE</);
});

test("an uploaded PDF replaces repeated approved text, retains skipped fields, and exports exact transaction changes", async () => {
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
  Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const pdf = await PDFDocument.create();
  const bold = await pdf.embedFont(StandardFonts.TimesRomanBold);
  const face = await pdf.embedFont(StandardFonts.Helvetica);
  for (let index = 0; index < 2; index++) {
    const page = pdf.addPage([612, 792]);
    page.drawRectangle({ x: 20, y: 743, height: 30, width: 575, color: rgb(.92, .95, .98) });
    const draw = (text: string, x: number, y: number, font = face) => page.drawText(text, { x, y, font, size: 11 });
    draw("Account Name: Original Demo Holder", 36, 754, bold);
    draw("Branch: Old Branch", 36, 724);
    draw("Account No. : AC 55622", 280, 724);
    draw("Reporting time: 2026-02-01 08:30:00 GMT", 36, 705);
    if (!index) draw("Opening balance: 10.00", 36, 684);
    const positions = [36, 132, 340, 412, 493];
    ["Date", "Description", "Debit", "Credit", "Balance"].forEach((value, i) => draw(value, positions[i], 645));
    (index === 0 ? ["31-Jan-2026", "GEN STFF SAL", "", "25.00", "35.00"] : ["31-Jan-2026", "ATM CASH", "4.00", "", "31.00"])
      .forEach((value, i) => { if (value) draw(value, positions[i], 625); });
  }
  const data = await pdf.save();
  const file = new File([Uint8Array.from(data).buffer], "ledger.pdf", { type: "application/pdf" });
  const open = (bytes: Uint8Array) => getDocument({ data: bytes, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep, fontExtraProperties: true });
  const task = open(Uint8Array.from(data));
  try {
    const original = await task.promise;
    const source = await inspectUploadedStatement(file, await collectPdfText(original));
    assert.equal(source.ledger?.rows.length, 2, source.ledgerMessage);
    assert.equal(source.fields.filter((field) => field.field === "holder").length, 2);
    const profile = { ...initialProfile, holder: "New Demo Holder" };
    const settings = { ...initialStatementSettings, salaryMode: "total" as const, salaryTotal: "40.01", debit: "5.00", shiftMonths: "1" };
    const snapshot = prepareSampleStatement({ ...source.ledger!, profile, reporting, settings, edits: {},
      descriptions: { templates: ghCatalog, excluded: [], company: "Demo Company", batch: 1 } });
    const edits = Object.fromEntries(source.fields.filter((field) => field.field === "holder" || field.field === "reporting").map(({ id }) => [id, { approved: true }]));
    const result = await exportUploadedStatement(planUploadedStatement(source, edits, profile, reporting, settings, snapshot), original);
    const exported = open(new Uint8Array(await result.blob.arrayBuffer()));
    try {
      const doc = await exported.promise;
      for (let index = 1; index <= doc.numPages; index++) {
        const text = (await (await doc.getPage(index)).getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
        assert.match(text, /New Demo Holder/);
        assert.doesNotMatch(text, /Original Demo Holder/);
        assert.match(text, /Old Branch/);
        assert.match(text, /AC 55622/);
        assert.match(text, /18:17:09 GMT/);
        assert.match(text, /28-Feb-2026/);
        assert.ok(text.includes(snapshot.rows[index - 1].description));
        assert.match(text, index === 1 ? /40\.01/ : /45\.01/);
        assert.match(text, /SAMPLE/);
      }
    } finally {
      await exported.destroy();
    }
    await saveQaFiles(file, result.blob, "pdf");
  } finally {
    await task.destroy();
  }
});
