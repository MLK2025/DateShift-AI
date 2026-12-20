import type { PageViewport, PDFPageProxy } from "pdfjs-dist";
import { sampledColorStyle, type PdfTextSpan } from "./document-text";
import { renderPdfCanvas } from "./pdf-word-positioned";
import { matchOcrFont, type OcrFontMatch } from "./ocr-font";

export type OcrReader = {
  recognize: (canvas: HTMLCanvasElement, progress: (fraction: number) => void, signal?: AbortSignal, sparse?: boolean) => Promise<string>;
  close: () => Promise<unknown>;
};

export type PdfOcrProgress = { page: number; pages: number; stage: "reading" | "recognizing"; fraction?: number };
export type PdfOcrOptions = {
  mode: "auto" | "all";
  matchFonts?: boolean;
  signal?: AbortSignal;
  onProgress?: (progress: PdfOcrProgress) => void;
  createReader?: (signal?: AbortSignal) => Promise<OcrReader>;
};

type OcrWord = { line: string; x: number; y: number; width: number; height: number; text: string; confidence: number };

function parseWords(tsv: string) {
  return tsv.split(/\r?\n/).flatMap((row): OcrWord[] => {
    const [level, page, block, paragraph, line, , left, top, w, h, conf, ...value] = row.split("\t");
    if (level !== "5") return [];
    const [x, y, width, height, confidence] = [left, top, w, h, conf].map(Number);
    const text = value.join(" ").trim();
    if (!text || ![x, y, width, height, confidence].every(Number.isFinite) || width <= 0 || height <= 0 || confidence < 0) return [];
    return [{ line: [page, block, paragraph, line].join(":"), x, y, width, height, text, confidence }];
  });
}

function mergeWords(primary: OcrWord[], secondary: OcrWord[]) {
  const additional = secondary.filter((word) => word.confidence >= 50 && !primary.some((prior) => {
    const overlap = Math.max(0, Math.min(word.x + word.width, prior.x + prior.width) - Math.max(word.x, prior.x))
      * Math.max(0, Math.min(word.y + word.height, prior.y + prior.height) - Math.max(word.y, prior.y));
    return overlap > Math.min(word.width * word.height, prior.width * prior.height) * .2;
  })).map((word) => ({ ...word, line: `alternate:${word.line}` }));
  return Array.from(Map.groupBy([...primary, ...additional], (word) => word.line).values())
    .sort((a, b) => Math.min(...a.map((word) => word.y)) - Math.min(...b.map((word) => word.y)))
    .flatMap((line) => line.sort((a, b) => a.x - b.x));
}

function contrastScan(source: HTMLCanvasElement) {
  const canvas = document.createElement("canvas");
  canvas.width = source.width;
  canvas.height = source.height;
  const context = canvas.getContext("2d", { willReadFrequently: true })!;
  context.drawImage(source, 0, 0);
  const image = context.getImageData(0, 0, canvas.width, canvas.height);
  for (let i = 0; i < image.data.length; i += 4) {
    const luminance = .299 * image.data[i] + .587 * image.data[i + 1] + .114 * image.data[i + 2];
    const value = Math.min(255, luminance * 255 / 170);
    image.data[i] = image.data[i + 1] = image.data[i + 2] = value;
  }
  context.putImageData(image, 0, 0);
  return canvas;
}

export function indexOcrWords(tsv: string, viewport: PageViewport, pageNumber: number, context: CanvasRenderingContext2D, matchFonts = false, alternate?: string) {
  const words = alternate ? mergeWords(parseWords(tsv), parseWords(alternate)) : parseWords(tsv);
  const lines = Map.groupBy(words, (word) => word.line);
  const metrics = new Map<string, { baseline: number; height: number; font?: OcrFontMatch }>();
  const median = (values: number[]) => values.sort((a, b) => a - b)[Math.floor(values.length / 2)];
  for (const [line, members] of lines) {
    const letters = members.filter(({ text }) => /[\p{L}\p{N}]/u.test(text));
    const sample = letters.length ? letters : members;
    const baseline = median(sample.map(({ y, height }) => y + height));
    const representative = matchFonts && sample.filter(({ confidence, text }) => confidence >= 50 && text.length >= 3)
      .sort((a, b) => Math.abs(a.text.length - 8) - Math.abs(b.text.length - 8))[0];
    const font = representative ? matchOcrFont(context, representative) : undefined;
    metrics.set(line, { baseline: font?.baseline ?? baseline, font, height: median(sample.map(({ height }) => height)) });
  }

  let text = "";
  const spans: PdfTextSpan[] = [];
  for (const word of words) {
    const { baseline, height, font } = metrics.get(word.line)!;
    const [x, y] = viewport.convertToPdfPoint(word.x, baseline);
    const [advanceX, advanceY] = viewport.convertToPdfPoint(word.x + word.width, baseline);
    const start = text.length;
    text += word.text;
    spans.push({
      pageNumber, pageHeight: viewport.height / viewport.scale, start, end: text.length, text: word.text, x, y, width: word.width / viewport.scale,
      height: Math.max(height, word.height) * 1.17 / viewport.scale,
      rotation: Math.atan2(advanceY - y, advanceX - x) * 180 / Math.PI,
      layout: { x: word.x / viewport.scale, y: (viewport.height - baseline) / viewport.scale, rotation: 0 },
      ocr: { confidence: word.confidence, above: (baseline - word.y) / viewport.scale,
        below: (word.y + word.height - baseline) / viewport.scale, fontSize: font ? font.size / viewport.scale : undefined },
      fontFamily: font?.fontFamily, bold: font?.bold, italic: font?.italic,
      ...sampledColorStyle(context, word.x, word.y + word.height, word.width, word.height),
    });
    text += " ";
  }
  return { text, spans };
}

export async function recognizePdfPage(page: PDFPageProxy, reader: OcrReader, progress: (fraction: number) => void, signal?: AbortSignal, matchFonts = false) {
  const base = page.getViewport({ scale: 1 });
  // Render each page separately to bound memory on long or oversized scans.
  const viewport = page.getViewport({ scale: Math.min(3.6, 2800 / Math.max(base.width, base.height)) });
  const canvas = await renderPdfCanvas(page, viewport, signal);
  try {
    if (!matchFonts) {
      const words = await reader.recognize(canvas.canvas, progress, signal);
      return indexOcrWords(words, viewport, page.pageNumber, canvas);
    }
    // The normalized pass recovers text inside light shaded boxes. The original
    // pass can recover text on a dark or faded background that normalization loses.
    const enhanced = contrastScan(canvas.canvas);
    let words: string;
    try {
      words = await reader.recognize(enhanced, (fraction) => progress(fraction * .5), signal, true);
    } finally { enhanced.width = 0; enhanced.height = 0; }
    signal?.throwIfAborted();
    const original = await reader.recognize(canvas.canvas, (fraction) => progress(.5 + fraction * .5), signal, true);
    return indexOcrWords(words, viewport, page.pageNumber, canvas, true, original);
  } finally {
    canvas.canvas.width = 0;
    canvas.canvas.height = 0;
  }
}
