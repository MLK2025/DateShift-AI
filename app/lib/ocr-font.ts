import { sampledColorStyle, type PdfColor } from "./document-text";

export const ocrFontFamilies = ["sans-serif", "serif", "monospace", "Arial", "Calibri", "Times New Roman", "Cambria", "Georgia", "Courier New"] as const;
export type OcrFontFamily = typeof ocrFontFamilies[number];
export type OcrFontMatch = { fontFamily: OcrFontFamily; bold: boolean; italic: boolean; size: number; baseline: number };
type WordImage = { x: number; y: number; width: number; height: number; text: string };

const white: PdfColor = { red: 1, green: 1, blue: 1 };
const black: PdfColor = { red: 0, green: 0, blue: 0 };
const rgb = (color: PdfColor) => [color.red * 255, color.green * 255, color.blue * 255];

export function ocrFontCss(family: OcrFontFamily) {
  if (family === "serif" || family === "sans-serif" || family === "monospace") return family;
  const fallback = family === "Courier New" ? "monospace" : /Times|Cambria|Georgia/.test(family) ? "serif" : "sans-serif";
  return `"${family}", ${fallback}`;
}

/** Compare the printed glyph shapes with standard font families and weights. */
export function matchOcrFont(context: CanvasRenderingContext2D, word: WordImage): OcrFontMatch | undefined {
  if (word.width < 5 || word.height < 5) return undefined;
  const canvas = document.createElement("canvas");
  canvas.width = 80;
  canvas.height = 28;
  const normalized = canvas.getContext("2d", { willReadFrequently: true });
  if (!normalized) return undefined;
  try {
    normalized.drawImage(context.canvas, word.x, word.y, word.width, word.height, 0, 0, canvas.width, canvas.height);
    const colors = sampledColorStyle(context, word.x, word.y + word.height, word.width, word.height);
    const background = rgb(colors.backgroundColor ?? white);
    const ink = rgb(colors.textColor ?? black).map((value, index) => value - background[index]);
    const contrast = ink.reduce((sum, value) => sum + value * value, 0);
    if (contrast < 400) return undefined;
    const observed = normalized.getImageData(0, 0, canvas.width, canvas.height).data;
    const mask = Array.from({ length: canvas.width * canvas.height }, (_, index) => Math.max(0, Math.min(1,
      ink.reduce((sum, value, channel) => sum + (observed[index * 4 + channel] - background[channel]) * value, 0) / contrast)));
    let best: (OcrFontMatch & { score: number }) | undefined;
    for (const fontFamily of ocrFontFamilies) {
      for (const bold of [false, true]) {
        for (const italic of [false, true]) {
          normalized.resetTransform();
          normalized.fillStyle = "white";
          normalized.fillRect(0, 0, canvas.width, canvas.height);
          normalized.font = `${italic ? "italic " : ""}${bold ? "bold " : ""}48px ${ocrFontCss(fontFamily)}`;
          const metrics = normalized.measureText(word.text);
          const w = metrics.actualBoundingBoxLeft + metrics.actualBoundingBoxRight;
          const h = metrics.actualBoundingBoxAscent + metrics.actualBoundingBoxDescent;
          if (w <= 0 || h <= 0) continue;
          normalized.scale(canvas.width / w, canvas.height / h);
          normalized.fillStyle = "black";
          normalized.fillText(word.text, metrics.actualBoundingBoxLeft, metrics.actualBoundingBoxAscent);
          normalized.resetTransform();
          const pixels = normalized.getImageData(0, 0, canvas.width, canvas.height).data;
          const error = mask.reduce((sum, value, index) => sum + Math.abs(value - (1 - pixels[index * 4] / 255)), 0) / mask.length;
          const proportion = Math.abs(Math.log((word.width / word.height) / (w / h)));
          const score = error + proportion * .12;
          if (!best || score < best.score) best = { fontFamily, bold, italic, size: word.height * 48 / h,
            baseline: word.y + word.height * metrics.actualBoundingBoxAscent / h, score };
        }
      }
    }
    if (!best) return undefined;
    const { fontFamily, bold, italic, size, baseline } = best;
    return { fontFamily, bold, italic, size: Math.min(word.height * 1.85, Math.max(word.height, size)), baseline };
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}
