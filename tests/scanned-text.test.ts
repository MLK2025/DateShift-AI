import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import { PDFDocument } from "pdf-lib";
import { collectPdfText, type DocumentExtraction, type PdfTextSpan } from "../app/lib/document-text";
import { resolveScanAlignment, scannedTextChanges, scannedTextRegions, scanSpanBounds, selectScanWords } from "../app/lib/scanned-text";
import { matchOcrFont } from "../app/lib/ocr-font";
import { writeUploadedPdf } from "../app/lib/uploaded-statement-pdf";

test("edits only changed words and protects the visible SAMPLE footer", () => {
  const locations = [["Alpha", 0, 5, 20, 200], ["beta", 6, 10, 52, 200], ["gamma", 11, 16, 80, 200], ["SAMPLE", 17, 23, 20, 20]] as const;
  const spans: PdfTextSpan[] = locations.map(([text, start, end, x, y]) => ({ text, start, end, pageNumber: 1, x, y,
    width: text.length * 5, height: 10, rotation: 0, ocr: { confidence: 95, above: 8, below: 2 } }));
  const extraction: DocumentExtraction = { kind: "pdf", text: "Alpha beta gamma SAMPLE", pdfSpans: spans };
  const regions = scannedTextRegions(extraction);
  assert.equal(regions.length, 1);
  assert.equal(regions[0].original, "Alpha beta gamma");
  assert.deepEqual(scannedTextChanges(regions, { [regions[0].id]: { approved: false, value: "Alpha delta gamma" } }), []);
  const change = scannedTextChanges(regions, { [regions[0].id]: { approved: true, value: "Alpha delta gamma", family: "serif", emphasis: "bold" } })[0];
  assert.deepEqual([change.start, change.original, change.updated], [6, "beta", "delta"]);
  assert.deepEqual(change.scannedStyle, { family: "serif", bold: true, italic: false });
  const inserted = scannedTextChanges(regions, { [regions[0].id]: { approved: true, value: "Alpha new beta gamma" } })[0];
  assert.deepEqual([inserted.original, inserted.updated], ["beta", "new beta"]);
  const single = selectScanWords(extraction, regions[0], 1, 1);
  assert.equal(single.original, "beta");
  assert.notEqual(single.id, regions[0].id);
  const reversed = selectScanWords(extraction, regions[0], 2, 1);
  assert.equal(reversed.original, "beta gamma");
  assert.equal(selectScanWords(extraction, regions[0], 0, 2).id, regions[0].id);
  const selected = scannedTextChanges([single], { [single.id]: { approved: true, value: "new", alignment: "right" } })[0];
  assert.deepEqual([selected.start, selected.original, selected.updated, selected.scannedStyle?.alignment], [6, "beta", "new", "right"]);
  assert.deepEqual(scanSpanBounds(spans[1], 250), { left: 52, top: 42, right: 72, bottom: 52 });
});

test("detects original text anchors from nearby columns and centered headings", () => {
  const span = (text: string, x: number, y: number, width: number): PdfTextSpan => ({ text, start: 0, end: text.length,
    x, y, width, height: 12, rotation: 0, pageNumber: 1, ocr: { confidence: 99, above: 10, below: 2 } });
  const amount = span("100.00", 140, 200, 40);
  const more = span("1000.00", 132, 180, 48);
  const less = span("10.00", 148, 160, 32);
  assert.equal(resolveScanAlignment(undefined, [amount], [amount, more, less], 600, 792), "right");
  const title = span("REPORT", 270, 700, 60);
  assert.equal(resolveScanAlignment("auto", [title], [title], 600, 792), "center");
  const inline = span("NEXT", 335, 700, 30);
  assert.equal(resolveScanAlignment("auto", [title], [title, inline], 600, 792), "left");
  assert.equal(resolveScanAlignment("left", [amount], [amount, more, less], 600, 792), "left");
});

test("matches OCR glyph styling and edits an ordinary raster document in place", async () => {
  const require = createRequire(import.meta.url);
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
  const { createWorker, OEM, PSM } = await import("tesseract.js");
  const previousDocument = Object.getOwnPropertyDescriptor(globalThis, "document");
  Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const langPath = join(dirname(require.resolve("@tesseract.js-data/eng/package.json")), "4.0.0_best_int");
  const scan = createCanvas(1224, 1584);
  const context = scan.getContext("2d");
  context.fillStyle = "white";
  context.fillRect(0, 0, scan.width, scan.height);
  context.fillStyle = "#d6e7f2";
  context.fillRect(66, 109, 1100, 95);
  context.fillStyle = "#142136";
  context.font = "bold 42px serif";
  context.fillText("ARCHIVE COPY", 92, 167);
  const bounds = context.measureText("ARCHIVE");
  const matched = matchOcrFont(context, { text: "ARCHIVE", x: 92 - bounds.actualBoundingBoxLeft,
    y: 167 - bounds.actualBoundingBoxAscent, width: bounds.actualBoundingBoxLeft + bounds.actualBoundingBoxRight,
    height: bounds.actualBoundingBoxAscent + bounds.actualBoundingBoxDescent });
  assert.equal(matched?.fontFamily, "serif");
  assert.equal(matched?.bold, true);
  context.font = "32px sans-serif";
  context.fillText("Keep this entire line unchanged.", 92, 282);
  context.fillStyle = "#9c3c1e";
  context.font = "bold 22px sans-serif";
  context.fillText("SAMPLE", 1100, 1540);
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([612, 792]);
  page.drawImage(await pdf.embedPng(scan.toBuffer("image/png")), { x: 0, y: 0, width: 612, height: 792 });
  const data = Uint8Array.from(await pdf.save());
  const qa = process.env.DATESHIFT_SCAN_TEXT_QA;
  if (qa) await writeFile(join(qa, "source.pdf"), Buffer.from(data));
  const file = new File([data.buffer], "archive.pdf", { type: "application/pdf" });
  const open = (bytes: Uint8Array<ArrayBuffer>) => getDocument({ data: bytes, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep, fontExtraProperties: true });
  const task = open(Uint8Array.from(data));
  try {
    const source = await task.promise;
    const extraction = await collectPdfText(source, { mode: "all", matchFonts: true, createReader: async () => {
      const worker = await createWorker("eng", OEM.LSTM_ONLY, { langPath, cacheMethod: "none" });
      await worker.setParameters({ tessedit_pageseg_mode: PSM.SPARSE_TEXT });
      return { recognize: async (canvas) => (await worker.recognize(canvas.toDataURL(), {}, { text: false, tsv: true })).data.tsv ?? "",
        close: () => worker.terminate() };
    } });
    const regions = scannedTextRegions(extraction);
    const region = regions.find(({ original }) => original.includes("ARCHIVE"));
    assert.ok(region, extraction.text);
    assert.ok(region.spans[0].ocr?.fontSize);
    assert.equal(region.spans[0].fontFamily, "serif");
    assert.equal(region.spans[0].bold, true);
    const changes = scannedTextChanges(regions, { [region.id]: { approved: true, value: region.original.replace("ARCHIVE", "DEMO") } });
    const output = await writeUploadedPdf(file, source, extraction, changes);
    const result = open(new Uint8Array(await output.arrayBuffer()));
    try {
      const doc = await result.promise;
      const page = await doc.getPage(1);
      const text = (await page.getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
      assert.match(text, /DEMO/);
      assert.match(text, /COPY/);
      assert.match(text, /Keep\s+this\s+entire\s+line\s+unchanged/);
      assert.match(text, /SAMPLE/);
      assert.doesNotMatch(text, /ARCHIVE/);
      assert.deepEqual(page.view, [0, 0, 612, 792]);
      if (qa) await writeFile(join(qa, "edited.pdf"), Buffer.from(await output.arrayBuffer()));
    } finally { await result.destroy(); }
  } finally {
    await task.destroy();
    if (previousDocument) Object.defineProperty(globalThis, "document", previousDocument);
    else Reflect.deleteProperty(globalThis, "document");
  }
});
