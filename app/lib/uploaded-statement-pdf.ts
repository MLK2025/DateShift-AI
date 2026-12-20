import { PDFArray, PDFBool, PDFContentStream, PDFDocument, PDFName, PDFStream, StandardFonts, TextRenderingMode, beginText, degrees, endText, rgb,
  setFontAndSize, setTextMatrix, setTextRenderingMode, showText, type PDFOperator, type PDFFont, type PDFPage } from "pdf-lib";
import type { PDFDocumentProxy } from "pdfjs-dist";
import type { DocumentExtraction, PdfTextSpan } from "./document-text";
import { renderPdfCanvas } from "./pdf-word-positioned";
import { PdfWordFonts } from "./pdf-word-fonts";
import type { PdfCell } from "./uploaded-statement-source";
import { ocrFontCss, ocrFontFamilies, type OcrFontFamily } from "./ocr-font";
import { paintScannedPagePatches, type ScanPatchEdit } from "./scanned-page-patches";
import { isSampleFooter, resolveScanAlignment, type ScanAlignment } from "./scanned-text";

export type PdfStatementChange = { start: number; original: string; updated: string; slot?: PdfCell; right?: boolean; metadata?: boolean;
  group?: { value: string; index: number; key: string; suffix?: string };
  scannedStyle?: { family?: OcrFontFamily; bold?: boolean; italic?: boolean; alignment?: ScanAlignment } };

const black = { red: 0, green: 0, blue: 0 };
const white = { red: 1, green: 1, blue: 1 };
const mark = rgb(.61, .24, .12);

function fontFamily(span: Partial<PdfTextSpan>): OcrFontFamily {
  const name = `${span.fontName ?? ""} ${span.fontFamily ?? ""}`;
  const serif = /times|roman|georgia|cambria/i.test(name) || span.fontFamily === "serif";
  const mono = /courier|mono/i.test(name + (span.fontFamily ?? ""));
  return mono ? "monospace" : serif ? "serif" : "sans-serif";
}

function fontName(span: Partial<PdfTextSpan>) {
  const name = span.fontName ?? "";
  const family = fontFamily(span);
  const bold = span.bold || /bold|demi/i.test(name);
  const italic = span.italic || /italic|oblique/i.test(name);
  const style = Number(Boolean(bold)) + Number(Boolean(italic)) * 2;
  return (family === "monospace" ? [StandardFonts.Courier, StandardFonts.CourierBold, StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique]
    : family === "serif" ? [StandardFonts.TimesRoman, StandardFonts.TimesRomanBold, StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic]
      : [StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique])[style];
}

function scannedFont(span: PdfTextSpan, style: NonNullable<PdfStatementChange["scannedStyle"]>) {
  const bold = style.bold ?? Boolean(span.bold || /bold|demi/i.test(span.fontName ?? ""));
  const italic = style.italic ?? Boolean(span.italic || /italic|oblique/i.test(span.fontName ?? ""));
  const detected = ocrFontFamilies.find((family) => family === span.fontFamily);
  return { family: style.family ?? detected ?? fontFamily(span), bold, italic };
}

function measured(font: PDFFont, text: string) {
  try { return font.widthOfTextAtSize(text, 10); }
  catch { return Array.from(text).length * 5; }
}

function fragment(span: PdfTextSpan, start: number, end: number, font: PDFFont) {
  const length = measured(font, span.text) || 1;
  const offset = Math.max(0, start - span.start);
  const stop = Math.min(span.text.length, end - span.start);
  const prefix = measured(font, span.text.slice(0, offset)) / length * span.width;
  const text = span.text.slice(offset, stop);
  const theta = span.rotation * Math.PI / 180;
  return { text, x: span.x + Math.cos(theta) * prefix, y: span.y + Math.sin(theta) * prefix,
    width: measured(font, text) / length * span.width };
}

type Placement = { change: PdfStatementChange; spans: PdfTextSpan[]; font: PDFFont };
type SearchableRun = { text: string; x: number; y: number; size: number; angle: number; font: PDFFont };

const ocrStreamTag = PDFName.of("DateShiftOCR");

function taggedScanStreams(page: PDFPage) {
  const contents = page.node.Contents();
  if (!(contents instanceof PDFArray)) return [];
  return Array.from({ length: contents.size() }, (_, index) => index).flatMap((index) => {
    const stream = page.doc.context.lookup(contents.get(index));
    return stream instanceof PDFStream && stream.dict.get(ocrStreamTag) === PDFBool.True
      ? [{ index, rasterSample: stream.dict.get(PDFName.of("DateShiftRasterSample")) === PDFBool.True }] : [];
  });
}

function writeScanSearchLayer(page: PDFPage, runs: SearchableRun[], rasterSample: boolean) {
  const contents = page.node.Contents();
  if (contents instanceof PDFArray) for (const { index } of taggedScanStreams(page).reverse()) contents.remove(index);
  const operators: PDFOperator[] = [];
  const fontKeys = new Map<PDFFont, PDFName>();
  for (const { text, x, y, size, angle, font } of runs) {
    try {
      const encoded = font.encodeText(text);
      const key = fontKeys.get(font) ?? page.node.newFontDictionary(font.name, font.ref);
      fontKeys.set(font, key);
      const radians = angle * Math.PI / 180;
      const cos = Math.cos(radians), sin = Math.sin(radians);
      operators.push(beginText(), setFontAndSize(key, size), setTextRenderingMode(TextRenderingMode.Invisible),
        setTextMatrix(cos, sin, -sin, cos, x, y), showText(encoded), setTextRenderingMode(TextRenderingMode.Fill), endText());
    } catch { /* Non-encodable characters are still visible in the scan artwork. */ }
  }
  const context = page.doc.context;
  const stream = PDFContentStream.of(context.obj({ DateShiftOCR: true, DateShiftRasterSample: rasterSample }), operators);
  page.node.addContentStream(context.register(stream));
}

export async function writeUploadedPdf(
  source: Blob, rendered: PDFDocumentProxy, extraction: DocumentExtraction, changes: PdfStatementChange[], signal?: AbortSignal,
) {
  const original = await PDFDocument.load(await source.arrayBuffer());
  const output = await PDFDocument.create();
  const fonts = new Map<string, PDFFont>();
  const sourceFonts = new PdfWordFonts();
  const embeddedFonts = new Map<Uint8Array, PDFFont>();
  let initializedFonts = false;
  async function fontFor(span: Partial<PdfTextSpan>) {
    const name = fontName(span);
    let font = fonts.get(name);
    if (!font) { font = await output.embedFont(name); fonts.set(name, font); }
    return font;
  }
  async function fontForReplacement(change: PdfStatementChange, span: PdfTextSpan | undefined, fallback: PDFFont) {
    const style = change.scannedStyle;
    if (style && (style.family || style.bold !== undefined || style.italic !== undefined)) {
      const matched = span ? scannedFont(span, style) : { family: style.family, bold: style.bold, italic: style.italic };
      return fontFor({ fontFamily: matched.family, bold: matched.bold, italic: matched.italic });
    }
    if (!change.metadata || !span?.fontId) return fallback;
    if (!initializedFonts) {
      initializedFonts = true;
      await sourceFonts.readSource(rendered, signal, original);
    }
    const value = (change.group?.value ?? change.updated).replace(/\s+/g, " ");
    const sourceFont = sourceFonts.resolve(await rendered.getPage(span.pageNumber), span.fontId, span.fontFamily ?? "", value);
    const candidate = sourceFonts.embedded(sourceFont, value);
    if (!candidate) return fallback;
    const cached = embeddedFonts.get(candidate.bytes);
    if (cached) return cached;
    try {
      output.registerFontkit((await import("@pdf-lib/fontkit")).default);
      const embedded = await output.embedFont(candidate.bytes, { subset: true });
      embeddedFonts.set(candidate.bytes, embedded);
      return embedded;
    } catch {
      return fallback;
    }
  }
  const byPage = new Map<number, Placement[]>();
  let last = -1;
  const selected = changes.filter((change) => change.group || change.original !== change.updated).sort((a, b) => a.start - b.start);
  for (const change of selected) {
    const end = change.start + change.original.length;
    if (change.start >= 0 && (change.start < last || extraction.text.slice(change.start, end) !== change.original)) {
      throw new Error("Two approved PDF updates overlap or one value no longer matches the document.");
    }
    if (change.start >= 0) last = end;
    const spans = extraction.pdfSpans.filter((span) => span.end > change.start && span.start < end);
    const first = spans[0];
    const page = first?.pageNumber ?? change.slot?.page;
    if (!page || (first && spans.some((span) => span.pageNumber !== page
      || Math.abs((span.layout ?? span).y - (first.layout ?? first).y) > (span.ocr && first.ocr ? 4 : 2)
      || Math.abs((span.layout ?? span).rotation - (first.layout ?? first).rotation) > 1))) {
      throw new Error(`The PDF location for “${change.original}” cannot be safely replaced.`);
    }
    const placements = byPage.get(page) ?? [];
    placements.push({ change, spans, font: await fontFor(first ?? {}) });
    byPage.set(page, placements);
  }

  function wrapInSlots(value: string, boxes: { font: PDFFont; height: number; capacity: number }[]) {
    const lines = value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
    const result: string[] = [];
    for (const [index, box] of boxes.entries()) {
      if (index === boxes.length - 1) {
        result.push(lines.join("\n"));
        break;
      }
      const line = lines[0] ?? "";
      if (measured(box.font, line) * box.height / 10 <= box.capacity) {
        result.push(line);
        lines.shift();
        continue;
      }
      const words = line.split(/\s+/);
      let count = 1;
      while (count < words.length && measured(box.font, words.slice(0, count + 1).join(" ")) * box.height / 10 <= box.capacity) count++;
      result.push(words.slice(0, count).join(" "));
      lines[0] = words.slice(count).join(" ");
      if (!lines[0]) lines.shift();
    }
    return result;
  }

  async function searchableText(page: PDFPage, text: string, style: { x: number; y: number; size: number; font: PDFFont; angle: number }) {
    try {
      style.font.encodeText(text);
      page.pushOperators(setTextRenderingMode(TextRenderingMode.Invisible));
      page.drawText(text, { ...style, rotate: degrees(style.angle) });
      page.pushOperators(setTextRenderingMode(TextRenderingMode.Fill));
    } catch {
      // The page artwork already preserves text outside the PDF font encoding.
    }
  }

  async function replacement(page: PDFPage, value: string, placement: {
    x: number; y: number; angle: number; height: number; capacity: number; font: PDFFont;
    color: typeof black; right: boolean; alignment?: Exclude<ScanAlignment, "auto">; rasterFont?: ReturnType<typeof scannedFont>;
  }) {
    const { x, y, angle, height, capacity, font, color, right } = placement;
    let width = 0;
    let canvas: HTMLCanvasElement | undefined;
    let css = "";
    let rasterFont = placement.rasterFont;
    if (!rasterFont) {
      try { width = font.widthOfTextAtSize(value, height); }
      catch { rasterFont = { family: font.name.includes("Times") ? "serif" : font.name.includes("Courier") ? "monospace" : "sans-serif",
        italic: /Italic|Oblique/.test(font.name), bold: /Bold/.test(font.name) }; }
    }
    if (rasterFont) {
      css = `${rasterFont.italic ? "italic " : ""}${rasterFont.bold ? "bold " : ""}`;
      canvas = document.createElement("canvas");
      const context = canvas.getContext("2d")!;
      const family = ocrFontCss(rasterFont.family);
      context.font = `${css}${height}px ${family}`;
      width = context.measureText(value).width;
      css += `SIZEpx ${family}`;
    }
    const size = Math.min(height, height * capacity / Math.max(width, 1));
    if (size < 4.25) throw new Error(`“${value}” is too long for its PDF field. Shorten the replacement to fit the source layout.`);
    const actualWidth = width * size / height;
    const theta = angle * Math.PI / 180;
    const advance = right || placement.alignment === "right" ? capacity - actualWidth : placement.alignment === "center" ? (capacity - actualWidth) / 2 : 0;
    const drawX = x + Math.cos(theta) * advance;
    const drawY = y + Math.sin(theta) * advance;
    if (!canvas) {
      page.drawText(value, { x: drawX, y: drawY, rotate: degrees(angle), font, size, color: rgb(color.red, color.green, color.blue) });
      return;
    }
    const scale = 3;
    const descent = size * .3;
    const widthWithPadding = actualWidth + 1;
    const boxHeight = size * 1.55;
    canvas.width = Math.ceil(widthWithPadding * scale);
    canvas.height = Math.ceil(boxHeight * scale);
    const context = canvas.getContext("2d")!;
    context.scale(scale, scale);
    context.font = css.replace("SIZE", String(size));
    context.fillStyle = `rgb(${[color.red, color.green, color.blue].map((part) => Math.round(part * 255)).join(",")})`;
    context.fillText(value, 0, boxHeight - descent);
    try {
      const image = await output.embedPng(canvas.toDataURL("image/png"));
      page.drawImage(image, { x: drawX + Math.sin(theta) * descent, y: drawY - Math.cos(theta) * descent,
        width: widthWithPadding, height: boxHeight, rotate: degrees(angle) });
      if (placement.rasterFont) await searchableText(page, value, { x: drawX, y: drawY, size, font, angle });
    } finally { canvas.width = 0; canvas.height = 0; }
  }

  const markerFont = await fontFor({ bold: true });
  for (let number = 1; number <= original.getPageCount(); number++) {
    signal?.throwIfAborted();
    const placements = byPage.get(number);
    const sourceSpans = extraction.pdfSpans.filter((span) => span.pageNumber === number);
    let page: PDFPage;
    const pdfPage = placements ? await rendered.getPage(number) : undefined;
    const sourcePage = original.getPage(number - 1);
    const scannedEdits = Boolean(pdfPage && placements?.every(({ change, spans }) => change.scannedStyle && spans.length && spans.every((span) => span.ocr)));
    const nativeContent = scannedEdits ? await pdfPage!.getTextContent() : null;
    const nativeText = nativeContent?.items.flatMap((item) => "str" in item ? [item.str] : []).join(" ").trim() ?? "";
    const priorLayers = scannedEdits ? taggedScanStreams(sourcePage) : [];
    const localScan = scannedEdits && (!nativeText.replace(/\bSAMPLE\b/gi, "").trim() || priorLayers.length > 0);
    const scannedSample = sourceSpans.some(isSampleFooter);
    const nativeViewport = scannedEdits ? pdfPage!.getViewport({ scale: 1 }) : null;
    const vectorSample = Boolean(nativeViewport && !priorLayers.some((layer) => layer.rasterSample)
      && nativeContent?.items.some((item) => "str" in item && /^SAMPLE$/i.test(item.str.trim())
        && nativeViewport.height - nativeViewport.convertToViewportPoint(item.transform[4], item.transform[5])[1] < 60 * Math.max(1, nativeViewport.height / 792)));
    const originalCoordinates = !placements || localScan;
    if (originalCoordinates) {
      [page] = await output.copyPages(original, [number - 1]);
      output.addPage(page);
      if (localScan && pdfPage && placements) {
        const edits: ScanPatchEdit[] = placements.map(({ change, spans }) => ({ original: change.original, updated: change.updated,
          spans, font: scannedFont(spans[0], change.scannedStyle!), alignment: change.scannedStyle?.alignment }));
        const painted = await paintScannedPagePatches(page, pdfPage, sourceSpans, edits, signal);
        const excluded = new Set(placements.flatMap(({ spans }) => spans));
        const runs: SearchableRun[] = [];
        for (const span of sourceSpans) {
          if (excluded.has(span) || (vectorSample && isSampleFooter(span))) continue;
          runs.push({ text: span.text, x: span.x, y: span.y, size: span.ocr?.fontSize ?? span.height,
            angle: span.rotation, font: await fontFor(span) });
        }
        for (const { edit, x, y, size, angle } of painted) {
          const { change, font, spans } = placements[edits.indexOf(edit)];
          runs.push({ text: edit.updated.trim(), x, y, size, angle, font: await fontForReplacement(change, spans[0], font) });
        }
        writeScanSearchLayer(page, runs, scannedSample && !vectorSample);
      }
    } else {
      if (!placements || !pdfPage) throw new Error("The edited PDF page could not be read.");
      const viewport = pdfPage.getViewport({ scale: 1 });
      const scale = scannedEdits ? Math.min(3.5, Math.max(1, 3200 / Math.max(viewport.width, viewport.height)),
        Math.sqrt(14_000_000 / (viewport.width * viewport.height))) : Math.min(3, 2500 / Math.max(viewport.width, viewport.height));
      const raster = pdfPage.getViewport({ scale });
      const point = (x: number, y: number, angle: number) => {
        const [px, py] = viewport.convertToViewportPoint(x, y);
        return { x: px, y: viewport.height - py, angle: angle - pdfPage.rotate };
      };
      const positioned = placements.map(({ change, spans, font }) => {
        const end = change.start + change.original.length;
        const fragments = spans.map((span) => ({ ...fragment(span, change.start, end, font), span }));
        return { change, spans, font, end, fragments };
      });
      const artwork = await renderPdfCanvas(pdfPage, raster, signal);
      try {
        // Paint into the page image before embedding, so the old glyphs
        // aren't left in a separate, recoverable image behind an overlay.
        for (const { change, end, fragments } of positioned) {
          for (const item of fragments) {
            const { span } = item;
            const { x, y, angle } = point(item.x, item.y, span.rotation);
            const fill = span.backgroundColor ?? white;
            const nearStart = Math.max(change.start - span.start, 0);
            const nearEnd = Math.min(end - span.start, span.text.length);
            const leftPad = nearStart === 0 || /\s/.test(span.text[nearStart - 1]) ? .9 : 0;
            const rightPad = nearEnd === span.text.length || /\s/.test(span.text[nearEnd]) ? 1.3 : 0;
            const descender = span.ocr ? span.ocr.below + .85 : span.height * .27;
            const maskHeight = span.ocr ? span.ocr.above + span.ocr.below + 1.7 : span.height + descender + .8;
            artwork.save();
            artwork.scale(raster.scale, raster.scale);
            artwork.translate(x, viewport.height - y);
            artwork.rotate(-angle * Math.PI / 180);
            artwork.fillStyle = `rgb(${[fill.red, fill.green, fill.blue].map((color) => Math.round(color * 255)).join(",")})`;
            artwork.fillRect(-leftPad, descender - maskHeight, item.width + leftPad + rightPad, maskHeight);
            artwork.restore();
          }
        }
        const image = await output.embedPng(artwork.canvas.toDataURL("image/png"));
        page = output.addPage([viewport.width, viewport.height]);
        page.drawImage(image, { x: 0, y: 0, width: viewport.width, height: viewport.height });
      } finally {
        artwork.canvas.width = 0;
        artwork.canvas.height = 0;
      }
      for (const span of sourceSpans) {
        const font = await fontFor(span);
        const cuts = placements.filter(({ spans }) => spans.includes(span)).map(({ change }) => ({
          start: Math.max(span.start, change.start), end: Math.min(span.end, change.start + change.original.length),
        })).sort((a, b) => a.start - b.start);
        let start = span.start;
        for (const cut of [...cuts, { start: span.end, end: span.end }]) {
          if (cut.start > start) {
            const part = fragment(span, start, cut.start, font);
            await searchableText(page, part.text, { ...point(part.x, part.y, span.rotation), size: span.height, font });
          }
          start = Math.max(start, cut.end);
        }
      }
      const boxes = [];
      for (const { change, spans, font, end, fragments } of positioned) {
        if (!change.updated && !change.group) continue;
        const first = fragments[0];
        const last = fragments.at(-1);
        const start = first ? point(first.x, first.y, first.span.rotation) : { x: change.slot!.x, y: change.slot!.y, angle: change.slot!.rotation };
        let { x } = start;
        const { y, angle } = start;
        const sourceHeight = first?.span.height ?? change.slot!.height;
        const height = change.scannedStyle && first?.span.ocr?.fontSize ? first.span.ocr.fontSize : sourceHeight;
        let right = last ? point(last.x, last.y, last.span.rotation).x + last.width : change.slot!.right;
        if (first && Math.abs(((angle + 540) % 360) - 180) > 1) right = x + first.width;
        if (change.slot && Math.abs(((angle + 540) % 360) - 180) < 1) {
          if (change.right && change.slot.leftLimit !== undefined) x = Math.min(x, change.slot.leftLimit + 2);
          if (!change.right && change.slot.rightLimit !== undefined) right = Math.max(right, change.slot.rightLimit);
        }
        // An inline heading can use free space before the next field while the
        // ledger cells keep their source widths and numeric alignment.
        if (!change.scannedStyle && !change.slot && last && Math.abs(((angle + 540) % 360) - 180) < 1 && end === last.span.end) {
          const next = sourceSpans.filter((span) => !spans.includes(span)).map((span) => span.layout ?? point(span.x, span.y, span.rotation))
            .filter((span) => Math.abs(span.y - y) <= 4 && span.x >= right)
            .reduce((edge, span) => Math.min(edge, span.x - 3), viewport.width - 22);
          right = Math.max(right, Math.min(next, right + height * 14));
        }
        const color = first?.span.textColor ?? black;
        const rasterFont = change.scannedStyle && first && (first.span.ocr || change.scannedStyle.family)
          ? scannedFont(first.span, change.scannedStyle) : undefined;
        const alignment = change.scannedStyle && spans.length ? resolveScanAlignment(change.scannedStyle.alignment, spans, sourceSpans, viewport.width, viewport.height) : undefined;
        boxes.push({ change, x, y, angle, height, font: await fontForReplacement(change, first?.span, font), color, rasterFont, alignment,
          right: change.right ?? false, capacity: Math.max(right - x, 1) });
      }
      const wrapped = new Map<PdfStatementChange, string>();
      for (const group of Map.groupBy(boxes.filter(({ change }) => change.group), ({ change }) => change.group!.key).values()) {
        group.sort((a, b) => a.change.group!.index - b.change.group!.index);
        const input = group[0].change.group!.value;
        let values = wrapInSlots(input, group);
        let lastBox = group.at(-1)!;
        const added: typeof group = [];
        for (let line = 0; line < 4; line++) {
          const lastValue = values.at(-1) ?? "";
          if (!lastValue.includes("\n") && measured(lastBox.font, lastValue) * lastBox.height / 10 <= lastBox.capacity) break;
          if (Math.abs(lastBox.angle % 360) > 1 || lastBox.right) break;
          const y = lastBox.y - lastBox.height * 1.35;
          const rightEdge = lastBox.x + lastBox.capacity;
          const collides = (x: number, otherY: number, width: number, height: number) =>
            Math.abs(y - otherY) < Math.max(lastBox.height, height) * 1.07 && x < rightEdge && x + width > lastBox.x;
          if (y < 38 || sourceSpans.some((span) => {
            const position = span.layout ?? point(span.x, span.y, span.rotation);
            return collides(position.x, position.y, span.width, span.height);
          }) || boxes.some((box) => collides(box.x, box.y, box.capacity, box.height))) break;
          lastBox = { ...lastBox, y, change: { ...lastBox.change, group: undefined } };
          added.push(lastBox);
          values = wrapInSlots(input, [...group, ...added]);
        }
        if (values.some((line) => line.includes("\n"))) throw new Error("This PDF field has no room for the extra lines. Use fewer line breaks or a shorter value.");
        [...group, ...added].forEach(({ change }, index) =>
          wrapped.set(change, values[index] ? values[index] + (change.group?.suffix ?? "") : ""));
        boxes.push(...added);
      }
      for (const box of boxes) {
        const value = wrapped.get(box.change) ?? box.change.updated;
        if (value) await replacement(page, value, box);
      }
    }
    if (!scannedSample && !vectorSample) {
      const footerPage = await rendered.getPage(number);
      const footerView = footerPage.getViewport({ scale: 1 });
      const markerScale = Math.max(1, footerView.width / 612);
      const x = Math.max(5, footerView.width - 68 * markerScale);
      const [footX, footY] = originalCoordinates ? footerView.convertToPdfPoint(x, footerView.height - 16 * markerScale) : [x, 16 * markerScale];
      page.drawText("SAMPLE", { x: footX, y: footY, rotate: degrees(originalCoordinates ? footerPage.rotate : 0), size: 11 * markerScale, font: markerFont, color: mark });
    }
  }
  signal?.throwIfAborted();
  const bytes = await output.save();
  return new Blob([Uint8Array.from(bytes).buffer], { type: "application/pdf" });
}
