import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import { degrees, PDFDict, PDFDocument, PDFName, PDFNumber, PDFStream } from "pdf-lib";
import type { PDFPageProxy } from "pdfjs-dist";
import type { DocumentExtraction, PdfTextSpan } from "../app/lib/document-text";
import { writeUploadedPdf } from "../app/lib/uploaded-statement-pdf";

const require = createRequire(import.meta.url);
const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
const { createCanvas } = require(require.resolve("@napi-rs/canvas", { paths: [pdfRoot] }));
const background = { red: 215 / 255, green: 230 / 255, blue: 240 / 255 };
const foreground = { red: 25 / 255, green: 40 / 255, blue: 60 / 255 };

type Printed = { text: string; x: number; y: number; width: number; above: number; below: number; size: number };

function printed(ctx: CanvasRenderingContext2D, text: string, x: number, y: number, size: number): Printed {
  ctx.fillStyle = "#19283c";
  ctx.font = `bold ${size}px serif`;
  ctx.fillText(text, x, y);
  const metrics = ctx.measureText(text);
  return { text, x: x - metrics.actualBoundingBoxLeft, y, width: metrics.actualBoundingBoxLeft + metrics.actualBoundingBoxRight,
    above: metrics.actualBoundingBoxAscent, below: metrics.actualBoundingBoxDescent, size };
}

async function scanFixture(rotated: boolean) {
  const visualWidth = rotated ? 1620 : 2103;
  const visualHeight = rotated ? 2305 : 3094;
  const scan = createCanvas(visualWidth, visualHeight);
  const ctx = scan.getContext("2d") as CanvasRenderingContext2D;
  ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, visualWidth, visualHeight);
  ctx.fillStyle = "#d7e6f0"; ctx.fillRect(80, 350, visualWidth - 160, 170);
  // Small neighboring print and rules reproduce a compact scan layout.
  ctx.strokeStyle = "#65839a"; ctx.lineWidth = 2;
  for (let y = 550; y < 900; y += 27) {
    ctx.beginPath(); ctx.moveTo(82, y); ctx.lineTo(visualWidth - 82, y); ctx.stroke();
    printed(ctx, "UNCHANGED TABLE TEXT", 88, y - 6, 16);
  }
  const foregroundLayer = rotated ? createCanvas(visualWidth, visualHeight) : scan;
  const ink = foregroundLayer.getContext("2d") as CanvasRenderingContext2D;
  const target = printed(ink, "ARCHIVE", 112, 445, 35);
  const adjacent = printed(ink, "ADJACENT", target.x + target.width + 14, 445, 35);
  const above = printed(ink, "KEEP TOP ROW", 112, 397, 24);
  const below = printed(ink, "KEEP BOTTOM ROW", 112, 486, 24);
  const pdf = await PDFDocument.create();
  const page = pdf.addPage(rotated ? [841.92, 595.32] : [2104.014, 3095.116]);
  if (rotated) page.setRotation(degrees(90));
  const oriented = (canvas: HTMLCanvasElement, width: number, height: number) => {
    const canvasOut = createCanvas(width, height);
    const context = canvasOut.getContext("2d");
    if (rotated) { context.translate(0, height); context.rotate(-Math.PI / 2); context.drawImage(canvas, 0, 0, height, width); }
    else context.drawImage(canvas, 0, 0, width, height);
    return canvasOut.toBuffer("image/png");
  };
  const base = await pdf.embedPng(oriented(scan, rotated ? 1729 : visualWidth, rotated ? 1215 : visualHeight));
  page.drawImage(base, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() });
  if (rotated) {
    const overlay = await pdf.embedPng(oriented(foregroundLayer, visualHeight, visualWidth));
    page.drawImage(overlay, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() });
  }
  return { bytes: Uint8Array.from(await pdf.save()), visualWidth, visualHeight, words: [target, adjacent, above, below] };
}

function recognized(page: PDFPageProxy, fixture: Awaited<ReturnType<typeof scanFixture>>, replacement?: string): DocumentExtraction {
  const viewport = page.getViewport({ scale: 1 });
  const sx = viewport.width / fixture.visualWidth, sy = viewport.height / fixture.visualHeight;
  let text = "";
  const pdfSpans: PdfTextSpan[] = fixture.words.map((word, index) => {
    const value = index === 0 && replacement ? replacement : word.text;
    const [x, y] = viewport.convertToPdfPoint(word.x * sx, word.y * sy);
    const [nextX, nextY] = viewport.convertToPdfPoint(word.x * sx + 1, word.y * sy);
    const start = text.length;
    text += `${value} `;
    return { text: value, start, end: start + value.length, x, y, width: word.width * sx, height: (word.above + word.below) * sy,
      pageNumber: 1, pageHeight: viewport.height, rotation: Math.atan2(nextY - y, nextX - x) * 180 / Math.PI,
      layout: { x: word.x * sx, y: viewport.height - word.y * sy, rotation: 0 },
      ocr: { confidence: 99, above: word.above * sy, below: word.below * sy, fontSize: word.size * sy }, fontFamily: "serif", bold: true,
      backgroundColor: background, textColor: foreground };
  });
  return { kind: "pdf", text, pdfSpans, ocrPages: [1] };
}

function imageSizes(pdf: PDFDocument) {
  const page = pdf.getPage(0);
  const images = page.node.Resources()?.lookupMaybe(PDFName.of("XObject"), PDFDict);
  return (images?.entries() ?? []).flatMap(([, ref]) => {
    const stream = pdf.context.lookup(ref);
    if (!(stream instanceof PDFStream) || stream.dict.get(PDFName.of("Subtype"))?.toString() !== "/Image") return [];
    return [`${stream.dict.lookup(PDFName.of("Width"), PDFNumber).asNumber()}×${stream.dict.lookup(PDFName.of("Height"), PDFNumber).asNumber()}`];
  });
}

async function draw(page: PDFPageProxy, scale: number) {
  const viewport = page.getViewport({ scale });
  const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height));
  await page.render({ canvas, viewport }).promise;
  return { canvas, pixels: canvas.getContext("2d").getImageData(0, 0, canvas.width, canvas.height).data as Uint8ClampedArray };
}

for (const rotated of [true, false]) {
  test(`preserves original artwork outside a localized patch on a ${rotated ? "rotated layered" : "oversized single-image"} scan`, async () => {
    const previousDocument = Object.getOwnPropertyDescriptor(globalThis, "document");
    Object.assign(globalThis, { document: { createElement: () => createCanvas(1, 1) } });
    const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const open = (bytes: Uint8Array<ArrayBuffer>) => getDocument({ data: bytes, standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep });
    const fixture = await scanFixture(rotated);
    const original = open(Uint8Array.from(fixture.bytes));
    try {
      const doc = await original.promise;
      const page = await doc.getPage(1);
      const extraction = recognized(page, fixture);
      const span = extraction.pdfSpans[0];
      if (rotated) {
        const overlapping = { ...extraction, pdfSpans: extraction.pdfSpans.map((item, index) => index === 1
          ? { ...item, layout: { ...span.layout!, x: span.layout!.x + span.width * .6 } } : item) };
        await assert.rejects(writeUploadedPdf(new Blob([fixture.bytes.buffer]), doc, overlapping,
          [{ start: span.start, original: span.text, updated: "DEMO", scannedStyle: {} }]), /overlaps nearby text/);
        await assert.rejects(writeUploadedPdf(new Blob([fixture.bytes.buffer]), doc, extraction,
          [{ start: span.start, original: span.text, updated: "VERY LONG WORDING THAT DOES NOT FIT THE ORIGINAL SCAN AREA", scannedStyle: {} }]), /too long/);
      }
      const output = await writeUploadedPdf(new Blob([fixture.bytes.buffer]), doc, extraction,
        [{ start: span.start, original: span.text, updated: "DEMO", metadata: true, scannedStyle: {} }]);
      const exported = open(new Uint8Array(await output.arrayBuffer()));
      try {
        const result = await exported.promise;
        const edited = await result.getPage(1);
        assert.deepEqual(edited.view, page.view);
        assert.equal(edited.rotate, page.rotate);
        const originalPdf = await PDFDocument.load(fixture.bytes);
        const outputPdf = await PDFDocument.load(await output.arrayBuffer());
        assert.ok(imageSizes(originalPdf).every((size) => imageSizes(outputPdf).includes(size)), "Original source images retain their pixel dimensions");
        const scale = rotated ? 1.15 : .45;
        const [before, after] = await Promise.all([draw(page, scale), draw(edited, scale)]);
        const bounds = page.getViewport({ scale: 1 });
        const left = span.layout!.x * scale - 3, right = (span.layout!.x + span.width) * scale + 3;
        const top = (bounds.height - span.layout!.y - span.ocr!.above) * scale - 3;
        const bottom = (bounds.height - span.layout!.y + span.ocr!.below) * scale + 3;
        const footerTop = before.canvas.height - 65 * Math.max(1, bounds.width / 612) * scale;
        let edits = 0, otherPixels = 0;
        for (let y = 0; y < before.canvas.height; y++) for (let x = 0; x < before.canvas.width; x++) {
          const index = (y * before.canvas.width + x) * 4;
          const changed = [0, 1, 2].some((channel) => before.pixels[index + channel] !== after.pixels[index + channel]);
          if (!changed) continue;
          if (x >= left && x <= right && y >= top && y <= bottom) edits++;
          else if (y < footerTop) otherPixels++;
        }
        assert.ok(edits > 20, "The selected word visibly changed");
        assert.equal(otherPixels, 0, "All pixels outside the patch and SAMPLE footer are identical");
        const text = (await edited.getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
        assert.match(text, /DEMO/); assert.doesNotMatch(text, /ARCHIVE/); assert.match(text, /SAMPLE/);
        if (rotated) {
          const originalBytes = fixture.bytes.slice();
          const anchored = await writeUploadedPdf(new Blob([fixture.bytes.buffer]), doc, extraction,
            [{ start: span.start, original: span.text, updated: "DEMO", scannedStyle: { alignment: "right" } }]);
          const anchoredTask = open(new Uint8Array(await anchored.arrayBuffer()));
          try {
            const anchoredPage = await (await anchoredTask.promise).getPage(1);
            const zoom = 2;
            const originalRender = await draw(page, zoom), anchoredRender = await draw(anchoredPage, zoom);
            const minX = Math.floor(span.layout!.x * zoom), maxX = Math.ceil((span.layout!.x + span.width) * zoom);
            const minY = Math.floor((bounds.height - span.layout!.y - span.ocr!.above) * zoom);
            const maxY = Math.ceil((bounds.height - span.layout!.y + span.ocr!.below) * zoom);
            const darkBounds = (render: Awaited<ReturnType<typeof draw>>) => {
              let right = -1, bottom = -1;
              for (let y = minY; y <= maxY; y++) for (let x = minX; x <= maxX; x++) {
                const index = (y * render.canvas.width + x) * 4;
                if (render.pixels[index] < 85 && render.pixels[index + 1] < 100 && render.pixels[index + 2] < 120) { right = Math.max(right, x); bottom = Math.max(bottom, y); }
              }
              return { right, bottom };
            };
            const beforeInk = darkBounds(originalRender), afterInk = darkBounds(anchoredRender);
            assert.ok(afterInk.right >= minX && Math.abs(afterInk.right - beforeInk.right) <= 2, "Replacement aligns to the source right edge");
            assert.ok(Math.abs(afterInk.bottom - beforeInk.bottom) <= 2, "Replacement shares the source baseline");
            assert.deepEqual(fixture.bytes, originalBytes, "The original bytes are unchanged");
          } finally { await anchoredTask.destroy(); }
          const reread = recognized(edited, fixture, "DEMO");
          const viewport = edited.getViewport({ scale: 1 });
          const [markX, markY] = viewport.convertToPdfPoint(viewport.width - 68, viewport.height - 16);
          reread.pdfSpans.push({ text: "SAMPLE", start: reread.text.length, end: reread.text.length + 6, x: markX, y: markY, width: 42, height: 11,
            pageNumber: 1, pageHeight: viewport.height, rotation: 90, layout: { x: viewport.width - 68, y: 16, rotation: 0 },
            ocr: { confidence: 99, above: 10, below: 0 } });
          reread.text += "SAMPLE";
          const revised = await writeUploadedPdf(output, result, reread,
            [{ start: 0, original: "DEMO", updated: "FINAL", scannedStyle: {} }]);
          const repeated = open(new Uint8Array(await revised.arrayBuffer()));
          try {
            const next = await (await repeated.promise).getPage(1);
            assert.equal(next.rotate, page.rotate);
            const searchable = (await next.getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
            assert.match(searchable, /FINAL/); assert.doesNotMatch(searchable, /DEMO|ARCHIVE/);
            assert.equal(searchable.match(/\bSAMPLE\b/g)?.length, 1);
          } finally { await repeated.destroy(); }
        }
        const qa = process.env.DATESHIFT_PRESERVE_QA;
        if (qa) await Promise.all([writeFile(join(qa, `${rotated ? "rotated" : "large"}-source.pdf`), fixture.bytes),
          writeFile(join(qa, `${rotated ? "rotated" : "large"}-edited.pdf`), Buffer.from(await output.arrayBuffer()))]);
      } finally { await exported.destroy(); }
    } finally {
      await original.destroy();
      if (previousDocument) Object.defineProperty(globalThis, "document", previousDocument);
      else Reflect.deleteProperty(globalThis, "document");
    }
  });
}
