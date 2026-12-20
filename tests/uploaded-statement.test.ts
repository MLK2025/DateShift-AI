import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import { degrees, PDFDocument, rgb, StandardFonts } from "pdf-lib";
import { collectPdfText } from "../app/lib/document-text";
import { ghCatalog } from "../app/lib/ghana-descriptions";
import { indexLedgerXml } from "../app/lib/ledger-docx";
import { rasterizePdf } from "../app/lib/scanned-pdf";
import { initialProfile, initialStatementSettings, prepareSampleStatement } from "../app/lib/sample-statement";
import { detectStatementFields, profileFromFields, type TextBlock } from "../app/lib/statement-fields";
import { saveStatementAs, statementSaveFormats } from "../app/lib/statement-save-format";
import { exportUploadedStatement, planUploadedStatement } from "../app/lib/uploaded-statement-export";
import { indexPdfStatement, inspectUploadedStatement } from "../app/lib/uploaded-statement-source";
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

test("raster export keeps page sizes, printed marks, and orientation without a hidden text layer", async () => {
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
  const previousDocument = Object.getOwnPropertyDescriptor(globalThis, "document");
  Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.HelveticaBold);
  for (const rotation of [0, 90]) {
    const page = pdf.addPage([180, 240]);
    page.setRotation(degrees(rotation));
    page.drawRectangle({ x: 20, y: 130, width: 100, height: 35, color: rgb(.8, .9, .96) });
    page.drawText("Test statement", { x: 26, y: 144, font, size: 10 });
    page.drawText("SAMPLE", { x: 100, y: 14, font, size: 14, color: rgb(.61, .24, .12) });
  }
  const open = (data: Uint8Array<ArrayBuffer>) => getDocument({ data, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep });
  const original = open(Uint8Array.from(await pdf.save()));
  try {
    const completed: number[][] = [];
    const scanned = await rasterizePdf(await original.promise, (done, total) => completed.push([done, total]));
    assert.deepEqual(completed, [[1, 2], [2, 2]]);
    assert.equal(scanned.type, "application/pdf");
    const exported = open(new Uint8Array(await scanned.arrayBuffer()));
    try {
      const result = await exported.promise;
      assert.equal(result.numPages, 2);
      for (const [i, box] of [[0, 0, 180, 240], [0, 0, 240, 180]].entries()) {
        const page = await result.getPage(i + 1);
        assert.deepEqual(page.view, box);
        assert.equal((await page.getTextContent()).items.length, 0);
        const canvas = createCanvas(box[2], box[3]);
        await page.render({ canvas, viewport: page.getViewport({ scale: 1 }) }).promise;
        const pixels = canvas.getContext("2d").getImageData(0, 0, box[2], box[3]).data;
        assert.ok(pixels.some((value: number, index: number) => index % 4 === 0 && value > 115 && value < 180 && pixels[index + 1] < 90), "SAMPLE ink is still visible");
        assert.ok(pixels.some((value: number, index: number) => index % 4 === 0 && value > 190 && value < 220 && pixels[index + 2] > 232), "colored page artwork is still visible");
      }
    } finally {
      await exported.destroy();
    }
  } finally {
    await original.destroy();
    if (previousDocument) Object.defineProperty(globalThis, "document", previousDocument);
    else Reflect.deleteProperty(globalThis, "document");
  }
});

test("native export does not re-convert files and presents three distinct format choices", async () => {
  assert.deepEqual(Object.keys(statementSaveFormats).sort(), ["docx", "pdf", "scanned-pdf"]);
  for (const format of ["pdf", "docx"] as const) {
    const prepared = { blob: new Blob(["native file"]), fileName: `statement-SAMPLE.${format}` };
    assert.equal(await saveStatementAs(prepared, format, format), prepared);
  }
});

test("recognizes a raster-only statement, updates approved fields and transactions, and marks the PDF SAMPLE", async () => {
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
  const { createWorker, OEM, PSM } = await import("tesseract.js");
  Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const langPath = join(dirname(require.resolve("@tesseract.js-data/eng/package.json")), "4.0.0_best_int");
  const scan = createCanvas(1836, 2372);
  const ctx = scan.getContext("2d");
  ctx.scale(3, 3);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, 612, 792);
  ctx.fillStyle = "#d8edf4";
  ctx.fillRect(25, 55, 562, 21);
  ctx.fillRect(25, 190, 562, 22);
  ctx.fillStyle = "#122239";
  ctx.font = "12px Arial";
  ctx.fillText("Account Name: Original Demo Holder", 36, 70);
  ctx.fillText("Account No.: 55662244", 36, 94);
  ctx.fillText("Opening balance: 10.00", 36, 118);
  ctx.fillText("GHS", 534, 118);
  ctx.fillText("Example layout artwork must stay in place.", 36, 285);
  const columns = [36, 148, 340, 412, 493];
  const row = (values: string[], y: number) => values.forEach((value, i) => ctx.fillText(value, columns[i], y));
  row(["Date", "Description", "Debit", "Credit", "Balance"], 172);
  row(["31-Jan-2026", "Monthly payroll", "", "25.00", "35.00"], 205);
  row(["31-Jan-2026", "Cash withdrawal", "4.00", "", "31.00"], 228);
  ctx.fillText("Summary of transactions", 340, 328);
  ctx.fillText("Credits", 36, 356);
  ctx.fillText("25.00", 306, 356);
  ctx.fillText("Debits", 36, 379);
  ctx.fillText("4.00", 306, 379);
  const pdf = await PDFDocument.create();
  const rasterPage = pdf.addPage([612, 792]);
  rasterPage.drawImage(await pdf.embedPng(scan.toBuffer("image/png")), { x: 0, y: 0, width: 612, height: 792 });
  const bytes = Uint8Array.from(await pdf.save());
  const file = new File([bytes.buffer], "scan.pdf", { type: "application/pdf" });
  const open = (data: Uint8Array<ArrayBuffer>) => getDocument({ data, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep, fontExtraProperties: true });
  const task = open(Uint8Array.from(bytes));
  try {
    const original = await task.promise;
    assert.equal((await (await original.getPage(1)).getTextContent()).items.length, 0);
    const recognized = await collectPdfText(original, {
      mode: "auto",
      createReader: async () => {
        const worker = await createWorker("eng", OEM.LSTM_ONLY, { langPath, cacheMethod: "none" });
        await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO });
        return {
          recognize: async (canvas) => (await worker.recognize(canvas.toDataURL(), {}, { text: false, tsv: true })).data.tsv ?? "",
          close: async () => { await worker.terminate(); },
        };
      },
    });
    assert.deepEqual(recognized.ocrPages, [1]);
    const source = await inspectUploadedStatement(file, recognized);
    const evidence = JSON.stringify(source.blocks.map(({ text, row }) => ({ text, row })));
    assert.equal(source.ledger?.rows.length, 2, `${source.ledgerMessage}\n${evidence}`);
    assert.equal(source.fields.find(({ field }) => field === "accountNumber")?.original, "55662244", evidence);
    assert.equal(source.fields.find(({ field }) => field === "credit")?.original, "25.00", evidence);
    assert.equal(source.fields.find(({ field }) => field === "debit")?.original, "4.00", evidence);
    const holder = source.fields.find(({ field }) => field === "holder");
    assert.equal(holder?.original, "Original Demo Holder", evidence);
    const profile = { ...initialProfile, holder: "Revised Demo Holder" };
    const settings = { ...initialStatementSettings, salaryMode: "total" as const, salaryTotal: "40.01", debit: "5.00", shiftMonths: "1" };
    const snapshot = prepareSampleStatement({ ...source.ledger!, profile, reporting, settings, edits: {},
      descriptions: { templates: ghCatalog, excluded: [], company: "Demo Company", batch: 1 } });
    const result = await exportUploadedStatement(planUploadedStatement(source, { [holder!.id]: { approved: true } }, profile, reporting, settings, snapshot), original);
    const exported = open(new Uint8Array(await result.blob.arrayBuffer()));
    try {
      const output = await exported.promise;
      assert.equal(output.numPages, 1);
      const page = await output.getPage(1);
      assert.deepEqual(page.view, [0, 0, 612, 792]);
      const text = (await page.getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
      assert.match(text, /Revised Demo Holder/);
      assert.match(text, /55662244/);
      assert.match(text.replace(/\s+/g, ""), /Examplelayoutartworkmuststayinplace/);
      assert.match(text, /28-Feb-2026/);
      assert.match(text, /40\.01/);
      assert.match(text, /45\.01/);
      assert.match(text, /SAMPLE/);
      assert.doesNotMatch(text, /Original Demo Holder|31-Jan-2026/);
      const { lines } = indexPdfStatement(await collectPdfText(output));
      const summaries = detectStatementFields(lines.flat());
      assert.equal(summaries.find(({ field }) => field === "credit")?.original, "40.01");
      assert.equal(summaries.find(({ field }) => field === "debit")?.original, "5.00");
    } finally {
      await exported.destroy();
    }
    await saveQaFiles(file, result.blob, "scan.pdf");
  } finally {
    await task.destroy();
  }
});

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (rows: string[][]) => `<w:tbl>${rows.map((row) => `<w:tr>${row.map((cell) => `<w:tc>${paragraph(cell)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

async function sourceWord() {
  const zip = new JSZip();
  const totals = table([["Currency", "GHS"], ["Opening balance", "10.00"], ["Closing balance", "31.00"]]);
  const summary = table([["Credits", "1,072,342.76"], ["Debits", "915,702.26"]]);
  const unrelated = table([["Credits", "1,072,342.76"]]);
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
    ${paragraph("Customer Name: Original Holder")}${totals}${paragraph("Summary of transactions")}${summary}${rows}${unrelated}<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>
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
  assert.deepEqual(source.fields.filter(({ field }) => field === "credit" || field === "debit").map(({ field, original }) => [field, original]),
    [["credit", "1,072,342.76"], ["debit", "915,702.26"]]);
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
  const text = indexWordText(xml).text;
  assert.match(text, /Summary of transactions\s+Credits\s+40\.01\s+Debits\s+5\.00/);
  assert.match(text, /Credits\s+1,072,342\.76/);
  assert.doesNotMatch(text, /915,702\.26/);
  const { ledger: finalLedger, summaries } = indexLedgerXml(xml);
  assert.deepEqual([summaries.credit[0].textContent, summaries.debit[0].textContent], ["40.01", "5.00"]);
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
    draw("Summary of transactions", 368, 593, bold);
    if (index === 0) {
      draw("Credits", 36, 565, bold);
      draw("25.00", 304, 565);
      draw("Debits", 36, 544, bold);
      draw("4.00", 304, 544);
    } else {
      draw("Credits: 25.00", 36, 565);
      draw("Debits: 4.00", 36, 544);
    }
    draw("Credits", 36, 420);
    draw("900.00", 304, 420);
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
    for (const [field, original] of [["credit", "25.00"], ["debit", "4.00"]]) {
      assert.deepEqual(source.fields.filter((match) => match.field === field).map((match) => [match.page, match.original]), [[1, original], [2, original]]);
    }
    const profile = { ...initialProfile, holder: "New Demo Holder" };
    const settings = { ...initialStatementSettings, salaryMode: "total" as const, salaryTotal: "40.01", debit: "5.00", shiftMonths: "1" };
    const snapshot = prepareSampleStatement({ ...source.ledger!, profile, reporting, settings, edits: {},
      descriptions: { templates: ghCatalog, excluded: [], company: "Demo Company", batch: 1 } });
    const edits = Object.fromEntries(source.fields.filter((field) => field.field === "holder" || field.field === "reporting").map(({ id }) => [id, { approved: true }]));
    const result = await exportUploadedStatement(planUploadedStatement(source, edits, profile, reporting, settings, snapshot), original);
    const exported = open(new Uint8Array(await result.blob.arrayBuffer()));
    try {
      const doc = await exported.promise;
      const { lines } = indexPdfStatement(await collectPdfText(doc));
      const summaryFields = detectStatementFields(lines.flat());
      for (const [field, original] of [["credit", "40.01"], ["debit", "5.00"]]) {
        assert.deepEqual(summaryFields.filter((match) => match.field === field).map((match) => [match.page, match.original]), [[1, original], [2, original]]);
      }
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
        assert.match(text, /Summary of transactions/);
        assert.match(text, /900\.00/);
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
