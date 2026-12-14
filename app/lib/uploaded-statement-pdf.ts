import { PDFDocument, StandardFonts, TextRenderingMode, degrees, rgb, setTextRenderingMode, type PDFFont, type PDFPage } from "pdf-lib";
import type { PDFDocumentProxy } from "pdfjs-dist";
import type { DocumentExtraction, PdfTextSpan } from "./document-text";
import { renderPdfCanvas } from "./pdf-word-positioned";
import type { PdfCell } from "./uploaded-statement-source";

export type PdfStatementChange = { start: number; original: string; updated: string; slot?: PdfCell; right?: boolean };

const black = { red: 0, green: 0, blue: 0 };
const white = { red: 1, green: 1, blue: 1 };
const mark = rgb(.61, .24, .12);

function fontName(span: Partial<PdfTextSpan>) {
  const name = span.fontName ?? "";
  const serif = /times|roman|serif|georgia|cambria/i.test(name) || span.fontFamily === "serif";
  const mono = /courier|mono/i.test(name + (span.fontFamily ?? ""));
  const bold = span.bold || /bold|demi/i.test(name);
  const italic = span.italic || /italic|oblique/i.test(name);
  const style = Number(Boolean(bold)) + Number(Boolean(italic)) * 2;
  return (mono ? [StandardFonts.Courier, StandardFonts.CourierBold, StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique]
    : serif ? [StandardFonts.TimesRoman, StandardFonts.TimesRomanBold, StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic]
      : [StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique])[style];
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

export async function writeUploadedPdf(
  source: Blob, rendered: PDFDocumentProxy, extraction: DocumentExtraction, changes: PdfStatementChange[],
) {
  const original = await PDFDocument.load(await source.arrayBuffer());
  const output = await PDFDocument.create();
  const fonts = new Map<string, PDFFont>();
  async function fontFor(span: Partial<PdfTextSpan>) {
    const name = fontName(span);
    let font = fonts.get(name);
    if (!font) { font = await output.embedFont(name); fonts.set(name, font); }
    return font;
  }
  const byPage = new Map<number, Placement[]>();
  let last = -1;
  const selected = changes.filter((change) => change.original !== change.updated).sort((a, b) => a.start - b.start);
  for (const change of selected) {
    const end = change.start + change.original.length;
    if (change.start >= 0 && (change.start < last || extraction.text.slice(change.start, end) !== change.original)) {
      throw new Error("Two approved PDF updates overlap or one value no longer matches the document.");
    }
    if (change.start >= 0) last = end;
    const spans = extraction.pdfSpans.filter((span) => span.end > change.start && span.start < end);
    const first = spans[0];
    const page = first?.pageNumber ?? change.slot?.page;
    if (!page || (first && spans.some((span) => span.pageNumber !== page || Math.abs(span.y - first.y) > 2 || Math.abs(span.rotation - first.rotation) > 1))) {
      throw new Error(`The PDF location for “${change.original}” cannot be safely replaced.`);
    }
    const placements = byPage.get(page) ?? [];
    placements.push({ change, spans, font: await fontFor(first ?? {}) });
    byPage.set(page, placements);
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
    color: typeof black; right: boolean;
  }) {
    const { x, y, angle, height, capacity, font, color, right } = placement;
    let width: number;
    let canvas: HTMLCanvasElement | undefined;
    let css = "";
    try { width = font.widthOfTextAtSize(value, height); }
    catch {
      const family = font.name.includes("Times") ? "serif" : font.name.includes("Courier") ? "monospace" : "sans-serif";
      css = `${/Italic|Oblique/.test(font.name) ? "italic " : ""}${/Bold/.test(font.name) ? "bold " : ""}`;
      canvas = document.createElement("canvas");
      const context = canvas.getContext("2d")!;
      context.font = `${css}${height}px ${family}`;
      width = context.measureText(value).width;
      css += `SIZEpx ${family}`;
    }
    const size = Math.min(height, height * capacity / Math.max(width, 1));
    if (size < 4.25) throw new Error(`“${value}” is too long for its PDF field. Shorten the replacement to fit the source layout.`);
    const actualWidth = width * size / height;
    const theta = angle * Math.PI / 180;
    const advance = right ? capacity - actualWidth : 0;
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
    const image = await output.embedPng(canvas.toDataURL("image/png"));
    page.drawImage(image, { x: drawX + Math.sin(theta) * descent, y: drawY - Math.cos(theta) * descent,
      width: widthWithPadding, height: boxHeight, rotate: degrees(angle) });
  }

  const markerFont = await fontFor({ bold: true });
  for (let number = 1; number <= original.getPageCount(); number++) {
    const placements = byPage.get(number);
    const sourceSpans = extraction.pdfSpans.filter((span) => span.pageNumber === number);
    let page: PDFPage;
    if (!placements) {
      [page] = await output.copyPages(original, [number - 1]);
      output.addPage(page);
    } else {
      const pdfPage = await rendered.getPage(number);
      const viewport = pdfPage.getViewport({ scale: 1 });
      const raster = pdfPage.getViewport({ scale: Math.min(3, 2500 / Math.max(viewport.width, viewport.height)) });
      const artwork = await renderPdfCanvas(pdfPage, raster);
      const image = await output.embedPng(artwork.canvas.toDataURL("image/png"));
      artwork.canvas.width = 0;
      artwork.canvas.height = 0;
      page = output.addPage([viewport.width, viewport.height]);
      page.drawImage(image, { x: 0, y: 0, width: viewport.width, height: viewport.height });
      const point = (x: number, y: number, angle: number) => {
        const [px, py] = viewport.convertToViewportPoint(x, y);
        return { x: px, y: viewport.height - py, angle: angle - pdfPage.rotate };
      };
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

      for (const { change, spans, font } of placements) {
        const end = change.start + change.original.length;
        const fragments = spans.map((span) => ({ ...fragment(span, change.start, end, font), span }));
        for (const item of fragments) {
          const { span } = item;
          const { x, y, angle } = point(item.x, item.y, span.rotation);
          const fill = span.backgroundColor ?? white;
          const theta = angle * Math.PI / 180;
          const nearStart = Math.max(change.start - span.start, 0);
          const nearEnd = Math.min(end - span.start, span.text.length);
          const leftPad = nearStart === 0 || /\s/.test(span.text[nearStart - 1]) ? .8 : 0;
          const rightPad = nearEnd === span.text.length || /\s/.test(span.text[nearEnd]) ? 1.2 : 0;
          const descender = span.height * .27;
          page.drawRectangle({
            x: x - Math.cos(theta) * leftPad + Math.sin(theta) * descender,
            y: y - Math.sin(theta) * leftPad - Math.cos(theta) * descender,
            width: item.width + leftPad + rightPad, height: span.height + descender + .7,
            rotate: degrees(angle), color: rgb(fill.red, fill.green, fill.blue),
          });
        }
        if (!change.updated) continue;
        const first = fragments[0];
        const last = fragments.at(-1);
        let x = first?.x ?? change.slot!.x;
        const y = first?.y ?? change.slot!.y;
        const rotation = first?.span.rotation ?? change.slot!.rotation;
        const height = first?.span.height ?? change.slot!.height;
        let right = last ? last.x + last.width : change.slot!.right;
        if (change.slot && Math.abs(rotation) < 1) {
          if (change.right && change.slot.leftLimit !== undefined) x = Math.min(x, change.slot.leftLimit + 2);
          if (!change.right && change.slot.rightLimit !== undefined) right = Math.max(right, change.slot.rightLimit);
        }
        // An inline heading can use free space before the next field while the
        // ledger cells keep their source widths and numeric alignment.
        if (!change.slot && last && Math.abs(rotation) < 1 && Math.abs(pdfPage.rotate) < 1 && end === last.span.end) {
          const next = sourceSpans.filter((span) => Math.abs(span.y - y) <= 2 && span.x >= right && !spans.includes(span))
            .reduce((edge, span) => Math.min(edge, span.x - 3), viewport.width - 22);
          right = Math.max(right, Math.min(next, right + height * 14));
        }
        const position = point(x, y, rotation);
        const color = first?.span.textColor ?? black;
        await replacement(page, change.updated, { ...position, height, font, color,
          right: change.right ?? false, capacity: Math.max(right - x, 1) });
      }
    }
    if (!sourceSpans.some((span) => span.text.trim() === "SAMPLE" && span.y < 60)) {
      page.drawText("SAMPLE", { x: Math.max(5, page.getWidth() - 68), y: 16, size: 11, font: markerFont, color: mark });
    }
  }
  const bytes = await output.save();
  return new Blob([Uint8Array.from(bytes).buffer], { type: "application/pdf" });
}
