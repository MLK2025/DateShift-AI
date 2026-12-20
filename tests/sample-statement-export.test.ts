import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import { ghCatalog } from "../app/lib/ghana-descriptions";
import { cellText, indexLedgerXml } from "../app/lib/ledger-docx";
import { generateMockTransactions } from "../app/lib/mock-transactions";
import { initialProfile, initialStatementSettings, prepareSampleStatement, sampleTransactionRow } from "../app/lib/sample-statement";
import { createSampleStatementPdf } from "../app/lib/sample-statement-pdf";
import { createSampleStatementWord, readSampleStatementTemplate } from "../app/lib/sample-statement-word";
import { findManualFields } from "../app/lib/statement-fields";
import { indexWordText } from "../app/lib/word-text";

const require = createRequire(import.meta.url);
const root = dirname(require.resolve("mammoth/package.json"));
Object.assign(globalThis, require(require.resolve("@xmldom/xmldom", { paths: [root] })));
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
const ns = "http://schemas.openxmlformats.org/package/2006/content-types";

async function makeTemplate(holder: "placeholder" | "unlabeled" | "missing" = "placeholder") {
  const zip = new JSZip();
  const table = (rows: string[][]) => `<w:tbl>${rows.map((row) => `<w:tr>${row.map((cell) =>
    `<w:tc><w:tcPr><w:shd w:fill="E6EDF5"/></w:tcPr><w:p><w:r><w:t>${cell}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
  const summary = table([["Currency", "USD"], ["Branch", "OLD BRANCH"], ["Opening Balance", "USD 10.00"], ["Closing Balance", "USD 12.00"], ["Total Debits", "USD 1.00"], ["Total Credits", "USD 3.00"]]);
  const rows = table([
    ["Date", "Time", "Description", "Reference", "Debit", "Credit", "Balance"],
    ["31-Jan-2026", "15:30:05", "Source pay", "111", "", "USD 3.00", "USD 13.00"],
    ["31-Jan-2026", "09:15", "Source debit", "222", "USD 1.00", "", "USD 12.00"],
  ]);
  zip.file("[Content_Types].xml", `<Types xmlns="${ns}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`);
  zip.file("_rels/.rels", `<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${office}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${office}/footer" Target="footer1.xml"/></Relationships>`);
  const headerHolder = holder === "placeholder" ? "<w:p><w:r><w:t>{{account_</w:t></w:r><w:r><w:t>holder}}</w:t></w:r></w:p>" : "";
  zip.file("word/header1.xml", `<w:hdr xmlns:w="${word}">${headerHolder}<w:p><w:r><w:t>Reporting time: {{reporting_time}}</w:t></w:r></w:p></w:hdr>`);
  zip.file("word/footer1.xml", `<w:ftr xmlns:w="${word}"><w:p><w:r><w:t>Original footer</w:t></w:r></w:p></w:ftr>`);
  const headingStyle = '<w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:sz w:val="42"/></w:rPr>';
  const heading = holder === "unlabeled" ? `<w:p><w:pPr><w:spacing w:before="2500"/></w:pPr><w:r>${headingStyle}<w:t xml:space="preserve">FORMER DEMO </w:t></w:r><w:r>${headingStyle}<w:t>HOLDER</w:t></w:r></w:p>
    <w:p><w:r><w:t>P O BOX XX123, ACCRA</w:t><w:tab/><w:t>ACCRA, 055 000 0000</w:t></w:r></w:p>
    <w:p><w:r><w:t>E:</w:t><w:tab/><w:t>M: 055 000 0000</w:t></w:r></w:p>
    <w:p><w:r><w:t>Product : STANDARD SAVINGS</w:t></w:r></w:p>` : "";
  zip.file("word/document.xml", `<w:document xmlns:w="${word}" xmlns:r="${office}"><w:body>${heading}${summary}${rows}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgMar w:top="900" w:bottom="900" w:left="1000" w:right="1000" w:header="420" w:footer="420"/></w:sectPr></w:body></w:document>`);
  return new File([await zip.generateAsync({ type: "arraybuffer" })], "test-template.docx");
}

test("one approved snapshot updates template rows and headers and exports a stamped PDF", async () => {
  const file = await makeTemplate();
  const source = await readSampleStatementTemplate(file);
  assert.deepEqual(source.times, ["15:30:05", "09:15"]);
  const snapshot = prepareSampleStatement({
    rows: [
      { id: "c1", date: "2026-01-31", time: source.times[0], description: "Payroll", reference: "TX1001", category: "Payroll", flow: "credit", payroll: true, amount: BigInt(300), locked: false },
      { id: "d1", date: "2026-01-31", time: source.times[1], description: "POS", reference: "TX1001", category: "POS", flow: "debit", payroll: false, amount: BigInt(100), locked: false },
    ],
    edits: { d1: { locked: true, amount: "1.07" } }, opening: BigInt(1000),
    profile: { ...initialProfile, holder: "Demo Trading & Supply", bank: "Example Bank", accountNumber: "0000001001",
      branch: "Accra Central", area: "Osu", digitalAddress: "GA-000-0000" },
    reporting: { date: "2026-02-01", time: "20:10:54", timezone: "GMT" },
    settings: { ...initialStatementSettings, shiftMonths: "1", salaryMode: "total", salaryTotal: "48.03", closing: "56.96" },
    descriptions: { templates: ghCatalog, excluded: [], company: "Demo Trading", batch: 1 },
  });
  const output = await createSampleStatementWord(snapshot, file);
  const zip = await JSZip.loadAsync(await output.blob.arrayBuffer());
  const body = await zip.file("word/document.xml")!.async("string");
  const parsed = indexLedgerXml(body);
  assert.equal(parsed.ledger.currency, "GHS");
  assert.match(body, /28-Feb-2026/);
  assert.match(body, /Accra Central/);
  assert.match(body, /GA-000-0000/);
  assert.match(body, /w:fill="E6EDF5"/);
  assert.deepEqual(parsed.ledger.transactions.map(({ description, debit, credit, balance }) => [description, debit, credit, balance]),
    snapshot.rows.map(({ description, debit, credit, balance }) => [description, debit, credit, balance]));
  assert.deepEqual(parsed.cashRows.map(({ reference }) => cellText(reference!)), snapshot.rows.map(({ reference }) => reference));
  assert.equal(new Set(snapshot.rows.map(({ reference }) => reference)).size, snapshot.rows.length);
  assert.ok(snapshot.rows.every(({ description, reference }) => description.includes(reference) && reference !== "TX1001"));
  const header = new DOMParser().parseFromString(await zip.file("word/header1.xml")!.async("string"), "application/xml").documentElement!.textContent;
  assert.match(header!, /Demo Trading & Supply/);
  assert.match(header!, /2026-03-01 20:10:54 GMT/);
  assert.doesNotMatch(header!, /\{\{/);
  const footer = await zip.file("word/footer1.xml")!.async("string");
  assert.match(footer, /Original footer/);
  assert.match(footer, />SAMPLE</);
  assert.deepEqual((await readSampleStatementTemplate(new File([output.blob], output.fileName))).times, ["09:15", "15:30:05"]);

  const pdf = await createSampleStatementPdf(snapshot);
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const task = getDocument({ data: new Uint8Array(await pdf.blob.arrayBuffer()), standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep });
  try {
    const doc = await task.promise;
    const text = (await (await doc.getPage(1)).getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
    for (const value of ["SAMPLE", "Demo Trading & Supply", "GA-000-0000", "2026-03-01 20:10:54 GMT", "48.03", "56.96",
      "09:15", "15:30:05", ...snapshot.rows.map(({ description }) => description)]) assert.ok(text.includes(value), value);
  } finally {
    await task.destroy();
  }

  const rows = generateMockTransactions("salary", "Demo Trading", 2, new Date("2026-07-01T00:00:00Z")).map(sampleTransactionRow);
  const long = prepareSampleStatement({
    rows, edits: {}, opening: BigInt(100000), profile: { ...snapshot.profile, periodStart: "", periodEnd: "" },
    reporting: snapshot.reporting, settings: { ...initialStatementSettings, salaryMode: "total", salaryTotal: "12000.03" },
    descriptions: { templates: ghCatalog, excluded: [], company: "Demo Trading", batch: 2 },
  });
  const standalone = await createSampleStatementWord(long);
  const multiPage = await createSampleStatementPdf(long);
  const standaloneZip = await JSZip.loadAsync(await standalone.blob.arrayBuffer());
  assert.match(await standaloneZip.file(/^word\/dateshift-sample-footer\d+\.xml$/)[0].async("string"), />SAMPLE</);
  const multiPageTask = getDocument({ data: new Uint8Array(await multiPage.blob.arrayBuffer()), standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep });
  try {
    const doc = await multiPageTask.promise;
    assert.ok(doc.numPages > 1);
    for (let number = 1; number <= doc.numPages; number++) {
      const page = await doc.getPage(number);
      assert.ok((await page.getTextContent()).items.some((item) => "str" in item && item.str === "SAMPLE"));
    }
  } finally {
    await multiPageTask.destroy();
  }
  const qa = process.env.DATESHIFT_STATEMENT_QA_DIR;
  if (qa) {
    await Promise.all([
      writeFile(join(qa, "sample-template.docx"), Buffer.from(await output.blob.arrayBuffer())),
      writeFile(join(qa, "sample-statement.docx"), Buffer.from(await standalone.blob.arrayBuffer())),
      writeFile(join(qa, "sample-statement.pdf"), Buffer.from(await multiPage.blob.arrayBuffer())),
    ]);
  }
});

test("replaces an unlabeled bold account name in its original Word template position", async () => {
  const sourceFile = await makeTemplate("unlabeled");
  const snapshot = prepareSampleStatement({
    rows: [
      { id: "credit", date: "2026-01-31", time: "15:30:05", description: "Test credit", reference: "TX1", category: "Payroll", flow: "credit", payroll: true, amount: BigInt(300), locked: false },
      { id: "debit", date: "2026-01-31", time: "09:15", description: "Test debit", reference: "TX2", category: "Debit", flow: "debit", payroll: false, amount: BigInt(100), locked: false },
    ],
    opening: BigInt(1000), edits: {}, profile: { ...initialProfile, holder: "MARTIN" },
    reporting: { date: "2026-02-01", time: "14:30", timezone: "GMT" }, settings: initialStatementSettings,
  });
  const result = await createSampleStatementWord(snapshot, sourceFile);
  const zip = await JSZip.loadAsync(await result.blob.arrayBuffer());
  const xml = await zip.file("word/document.xml")!.async("string");
  assert.doesNotMatch(xml, /Account holder:\s*MARTIN|FORMER DEMO|>HOLDER</);
  assert.equal(xml.match(/>MARTIN</g)?.length, 1);
  assert.match(xml, /w:before="2500"[\s\S]*<w:rFonts w:ascii="Arial"\/><w:b\/><w:sz w:val="42"\/>[\s\S]*>MARTIN<[\s\S]*P O BOX XX123, ACCRA/);
  assert.match(xml, /Product : STANDARD SAVINGS/);
  assert.match(await zip.file("word/footer1.xml")!.async("string"), />SAMPLE</);
  await assert.rejects(createSampleStatementWord(snapshot, await makeTemplate("missing")), /No existing account name/);
  const detected = await readSampleStatementTemplate(sourceFile);
  const name = detected.fields.find(({ field }) => field === "holder");
  const branch = detected.fields.find(({ field }) => field === "branch");
  const [manual] = findManualFields(detected.blocks, "Original footer", detected.fields);
  assert.equal(name?.original, "FORMER DEMO HOLDER");
  assert.equal(branch?.original, "OLD BRANCH");
  assert.ok(manual);

  const review = { fields: [...detected.fields, manual], edits: {
    [name!.id]: { approved: false, value: "REVIEWED DEMO NAME" },
    [branch!.id]: { approved: false, value: "SKIPPED BRANCH" },
    [manual.id]: { approved: true, value: "Approved footer edit" },
  } };
  const before = await createSampleStatementWord(snapshot, sourceFile, review);
  const draft = await JSZip.loadAsync(await before.blob.arrayBuffer());
  const draftBody = await draft.file("word/document.xml")!.async("string");
  assert.match(draftBody, /FORMER DEMO/);
  assert.doesNotMatch(draftBody, /REVIEWED DEMO NAME|MARTIN|SKIPPED BRANCH/);
  assert.match(draftBody, /OLD BRANCH/);
  assert.match(draftBody, /Test credit/);

  const after = await createSampleStatementWord(snapshot, sourceFile, {
    ...review, edits: { ...review.edits, [name!.id]: { ...review.edits[name!.id], approved: true } },
  });
  const approved = await JSZip.loadAsync(await after.blob.arrayBuffer());
  const approvedBody = await approved.file("word/document.xml")!.async("string");
  assert.match(indexWordText(approvedBody).text, /REVIEWED DEMO NAME/);
  assert.doesNotMatch(approvedBody, /FORMER DEMO|SKIPPED BRANCH|Account holder:/);
  assert.match(approvedBody, /OLD BRANCH/);
  assert.equal(indexLedgerXml(approvedBody).ledger.currency, "USD");
  assert.match(await approved.file("word/footer1.xml")!.async("string"), /Approved footer edit[\s\S]*>SAMPLE</);

  const placeholderFile = await makeTemplate();
  const parsed = await readSampleStatementTemplate(placeholderFile);
  const placeholder = parsed.fields.find(({ original }) => original === "{{account_holder}}");
  assert.equal(placeholder?.field, "holder");
  const example = await createSampleStatementWord(snapshot, placeholderFile, { fields: parsed.fields, edits: {
    [placeholder!.id]: { approved: true, value: "Approved placeholder" },
  } });
  const placeholderZip = await JSZip.loadAsync(await example.blob.arrayBuffer());
  const placeholderHeader = await placeholderZip.file("word/header1.xml")!.async("string");
  assert.match(new DOMParser().parseFromString(placeholderHeader, "application/xml").documentElement.textContent!, /Approved placeholder/);
  assert.match(placeholderHeader, /\{\{reporting_time\}\}/);
  const qa = process.env.DATESHIFT_STATEMENT_QA_DIR;
  if (qa) {
    await writeFile(join(qa, "unlabeled-heading-source.docx"), Buffer.from(await sourceFile.arrayBuffer()));
    await writeFile(join(qa, "unlabeled-heading-result.docx"), Buffer.from(await result.blob.arrayBuffer()));
  }
});
