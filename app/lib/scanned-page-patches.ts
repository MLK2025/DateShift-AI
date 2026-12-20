import { degrees, type PDFPage } from "pdf-lib";
import type { PDFPageProxy } from "pdfjs-dist";
import type { PdfColor, PdfTextSpan } from "./document-text";
import { ocrFontCss, type OcrFontFamily } from "./ocr-font";
import { renderPdfCanvas } from "./pdf-word-positioned";
import { resolveScanAlignment, scanSpanBounds, type ScanAlignment } from "./scanned-text";

type Rect = { left: number; top: number; right: number; bottom: number };
export type ScanPatchEdit = { original: string; updated: string; spans: PdfTextSpan[];
  font: { family: OcrFontFamily; bold: boolean; italic: boolean }; alignment?: ScanAlignment };
export type PaintedScanEdit = { edit: ScanPatchEdit; x: number; y: number; size: number; angle: number };

const white = { red: 1, green: 1, blue: 1 };
const black = { red: 0, green: 0, blue: 0 };
const rgb = (color: PdfColor) => [color.red * 255, color.green * 255, color.blue * 255];

function wordRect(span: PdfTextSpan, pageHeight: number): Rect {
  const point = span.layout ?? span;
  if (!span.ocr || Math.abs(point.rotation) > 1) throw new Error("This scan text could not be isolated safely. Try an upright scan.");
  return scanSpanBounds(span, pageHeight);
}

function union(rectangles: Rect[]): Rect {
  return { left: Math.min(...rectangles.map((rect) => rect.left)), top: Math.min(...rectangles.map((rect) => rect.top)),
    right: Math.max(...rectangles.map((rect) => rect.right)), bottom: Math.max(...rectangles.map((rect) => rect.bottom)) };
}

function overlap(a: Rect, b: Rect) {
  return Math.max(0, Math.min(a.right, b.right) - Math.max(a.left, b.left))
    * Math.max(0, Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top));
}

const area = (rect: Rect) => (rect.right - rect.left) * (rect.bottom - rect.top);

function pixels(rect: Rect, scale: number, width: number, height: number): Rect {
  return { left: Math.max(0, Math.floor(rect.left * scale)), top: Math.max(0, Math.floor(rect.top * scale)),
    right: Math.min(width, Math.ceil(rect.right * scale)), bottom: Math.min(height, Math.ceil(rect.bottom * scale)) };
}

/** Remove ink within the selected word rectangle while retaining the scanned background. */
function eraseWordInk(image: ImageData, rect: Rect, span: PdfTextSpan) {
  const { width, height, data } = image;
  const background = rgb(span.backgroundColor ?? white);
  const ink = rgb(span.textColor ?? black).map((value, index) => value - background[index]);
  const contrast = ink.reduce((sum, value) => sum + value * value, 0);
  if (contrast < 400) throw new Error("The printed text is too faint to isolate from its background.");
  const mask = new Uint8Array(width * height);
  const original = data.slice();
  const inkAmount = (index: number) => ink.reduce((sum, value, color) => sum + (original[index * 4 + color] - background[color]) * value, 0) / contrast;

  // A ruled cell or border that runs continuously through the word is part
  // of the source artwork. Do not erase it along with the glyphs.
  if (rect.left >= 2 && rect.right + 2 <= width) {
    for (let y = rect.top; y < rect.bottom; y++) {
      if (inkAmount(y * width + rect.left - 2) <= .45 || inkAmount(y * width + rect.right + 1) <= .45) continue;
      let dark = 0;
      for (let x = rect.left - 2; x < rect.right + 2; x++) if (inkAmount(y * width + x) > .45) dark++;
      if (dark >= (rect.right - rect.left + 4) * .96) throw new Error("A printed line crosses the selected text area. Choose a smaller text region.");
    }
  }
  if (rect.top >= 2 && rect.bottom + 2 <= height) {
    for (let x = rect.left; x < rect.right; x++) {
      if (inkAmount((rect.top - 2) * width + x) <= .45 || inkAmount((rect.bottom + 1) * width + x) <= .45) continue;
      let dark = 0;
      for (let y = rect.top - 2; y < rect.bottom + 2; y++) if (inkAmount(y * width + x) > .45) dark++;
      if (dark >= (rect.bottom - rect.top + 4) * .96) throw new Error("A printed line crosses the selected text area. Choose a smaller text region.");
    }
  }
  const bounds = Math.sqrt(contrast) * .55 + 12;
  let found = false;
  for (let y = rect.top; y < rect.bottom; y++) {
    for (let x = rect.left; x < rect.right; x++) {
      const index = y * width + x;
      const intensity = inkAmount(index);
      if (intensity < .025) continue;
      const residual = Math.hypot(...ink.map((value, channel) => original[index * 4 + channel] - background[channel] - intensity * value));
      if (residual <= bounds) { mask[index] = 1; found = true; }
    }
  }
  if (!found) throw new Error("The selected ink could not be isolated. Try another text region or a clearer scan.");

  // Include the softened edges of the glyphs without expanding beyond the
  // original word rectangle, where nearby printed text may begin.
  const core = mask.slice();
  for (let y = rect.top; y < rect.bottom; y++) {
    for (let x = rect.left; x < rect.right; x++) {
      const index = y * width + x;
      if ((x > rect.left && core[index - 1]) || (x + 1 < rect.right && core[index + 1])
        || (y > rect.top && core[index - width]) || (y + 1 < rect.bottom && core[index + width])) mask[index] = 1;
    }
  }

  const distanceLimit = Math.max(8, Math.min(45, rect.bottom - rect.top));
  const neighbor = (x: number, y: number, dx: number, dy: number) => {
    for (let distance = 1; distance <= distanceLimit; distance++) {
      const px = x + dx * distance, py = y + dy * distance;
      if (px < 0 || px >= width || py < 0 || py >= height) break;
      const index = py * width + px;
      if (!mask[index] && inkAmount(index) < .05) return { index, distance };
    }
    return undefined;
  };

  for (let y = rect.top; y < rect.bottom; y++) {
    for (let x = rect.left; x < rect.right; x++) {
      const index = y * width + x;
      if (!mask[index]) continue;
      const directions = [neighbor(x, y, -1, 0), neighbor(x, y, 1, 0), neighbor(x, y, 0, -1), neighbor(x, y, 0, 1)];
      const [left, right, above, below] = directions;
      const horizontal = left && right ? left.distance + right.distance : Infinity;
      const vertical = above && below ? above.distance + below.distance : Infinity;
      const pair = horizontal < vertical ? [left, right] : [above, below];
      const nearest = directions.filter((entry) => entry !== undefined).sort((a, b) => a.distance - b.distance)[0];
      for (let channel = 0; channel < 3; channel++) {
        data[index * 4 + channel] = pair[0] && pair[1] ?
          (original[pair[0].index * 4 + channel] * pair[1].distance + original[pair[1].index * 4 + channel] * pair[0].distance)
            / (pair[0].distance + pair[1].distance)
          : nearest ? original[nearest.index * 4 + channel] : background[channel];
      }
    }
  }
}

/** Retain the original page objects and add only the small, reviewed raster patches. */
export async function paintScannedPagePatches(page: PDFPage, rendered: PDFPageProxy, sourceSpans: PdfTextSpan[], edits: ScanPatchEdit[], signal?: AbortSignal) {
  const base = rendered.getViewport({ scale: 1 });
  const scale = Math.min(3.5, Math.max(1, 3200 / Math.max(base.width, base.height)), Math.sqrt(14_000_000 / (base.width * base.height)));
  const viewport = rendered.getViewport({ scale });
  const artwork = await renderPdfCanvas(rendered, viewport, signal);
  const painted: PaintedScanEdit[] = [];
  try {
    const width = artwork.canvas.width, height = artwork.canvas.height;
    const plans = edits.map((edit) => {
      const words = edit.spans.map((span) => wordRect(span, base.height));
      const box = union(words);
      const selected = new Set(edit.spans);
      const neighbor = sourceSpans.find((span) => {
        if (!span.ocr || selected.has(span)) return false;
        const other = wordRect(span, base.height);
        return overlap(box, other) > Math.min(area(box), area(other)) * .15;
      });
      if (neighbor) throw new Error(`The scan area for “${edit.original}” overlaps nearby text. Try editing a smaller region.`);
      return { edit, words, box, target: pixels(box, scale, width, height) };
    });
    for (const [index, plan] of plans.entries()) {
      if (plans.slice(0, index).some((prior) => overlap(prior.target, plan.target) > 0)) {
        throw new Error("Two text edits cover the same scan pixels. Approve them individually or use a smaller text region.");
      }
    }

    for (const { edit, words, box, target } of plans) {
      signal?.throwIfAborted();
      const crop = { left: Math.max(0, target.left - 3), top: Math.max(0, target.top - 3),
        right: Math.min(width, target.right + 3), bottom: Math.min(height, target.bottom + 3) };
      const surface = document.createElement("canvas");
      const patch = document.createElement("canvas");
      surface.width = crop.right - crop.left;
      surface.height = crop.bottom - crop.top;
      patch.width = target.right - target.left;
      patch.height = target.bottom - target.top;
      if (!patch.width || !patch.height) throw new Error("The selected scan region is outside the page.");
      try {
        const ctx = surface.getContext("2d", { willReadFrequently: true })!;
        ctx.drawImage(artwork.canvas, crop.left, crop.top, surface.width, surface.height, 0, 0, surface.width, surface.height);
        const image = ctx.getImageData(0, 0, surface.width, surface.height);
        for (const [index, word] of words.entries()) {
          const rect = pixels(word, scale, width, height);
          eraseWordInk(image, { left: rect.left - crop.left, top: rect.top - crop.top,
            right: rect.right - crop.left, bottom: rect.bottom - crop.top }, edit.spans[index]);
        }
        ctx.putImageData(image, 0, 0);
        const first = edit.spans[0];
        const value = edit.updated.trim();
        if (value) {
          const family = ocrFontCss(edit.font.family);
          const style = `${edit.font.italic ? "italic " : ""}${edit.font.bold ? "bold " : ""}`;
          const originalSize = (first.ocr?.fontSize ?? first.height) * scale;
          ctx.font = `${style}${originalSize}px ${family}`;
          let metrics = ctx.measureText(value);
          const left = box.left * scale - crop.left, right = box.right * scale - crop.left;
          const top = box.top * scale - crop.top, bottom = box.bottom * scale - crop.top;
          const availableWidth = right - left, availableHeight = bottom - top;
          const originalBaseline = (base.height - (first.layout ?? first).y) * scale - crop.top;
          const fit = Math.min(1, availableWidth / Math.max(1, metrics.actualBoundingBoxLeft + metrics.actualBoundingBoxRight),
            availableHeight / Math.max(1, metrics.actualBoundingBoxAscent + metrics.actualBoundingBoxDescent));
          const baselineFit = Math.min(fit, metrics.actualBoundingBoxAscent > 0 ? (originalBaseline - top) / metrics.actualBoundingBoxAscent : fit,
            metrics.actualBoundingBoxDescent > 0 ? (bottom - originalBaseline) / metrics.actualBoundingBoxDescent : fit);
          const size = originalSize * (baselineFit >= fit * .85 ? baselineFit : fit);
          if (size < originalSize * .45) throw new Error(`“${edit.updated}” is too long for the selected scan area. Use a shorter replacement.`);
          ctx.font = `${style}${size}px ${family}`;
          metrics = ctx.measureText(value);
          const alignment = resolveScanAlignment(edit.alignment, edit.spans, sourceSpans, base.width, base.height);
          const glyphWidth = metrics.actualBoundingBoxLeft + metrics.actualBoundingBoxRight;
          const inkLeft = alignment === "right" ? right - glyphWidth : alignment === "center" ? left + (availableWidth - glyphWidth) / 2 : left;
          const x = inkLeft + metrics.actualBoundingBoxLeft;
          const baseline = Math.max(top + metrics.actualBoundingBoxAscent, Math.min(originalBaseline, bottom - metrics.actualBoundingBoxDescent));
          ctx.save();
          ctx.beginPath(); ctx.rect(left, top, availableWidth, availableHeight); ctx.clip();
          const color = spanColor(first);
          ctx.fillStyle = color;
          ctx.fillText(value, x, baseline);
          ctx.restore();
          const at = viewport.convertToPdfPoint(x + crop.left, baseline + crop.top);
          const advance = viewport.convertToPdfPoint(x + crop.left + size, baseline + crop.top);
          painted.push({ edit, x: at[0], y: at[1], size: Math.hypot(advance[0] - at[0], advance[1] - at[1]),
            angle: Math.atan2(advance[1] - at[1], advance[0] - at[0]) * 180 / Math.PI });
        }
        patch.getContext("2d")!.drawImage(surface, target.left - crop.left, target.top - crop.top, patch.width, patch.height, 0, 0, patch.width, patch.height);
        const raster = await page.doc.embedPng(patch.toDataURL("image/png"));
        const [x, y] = viewport.convertToPdfPoint(target.left, target.bottom);
        const [rightX, rightY] = viewport.convertToPdfPoint(target.right, target.bottom);
        const [topX, topY] = viewport.convertToPdfPoint(target.left, target.top);
        page.drawImage(raster, { x, y, width: Math.hypot(rightX - x, rightY - y), height: Math.hypot(topX - x, topY - y),
          rotate: degrees(Math.atan2(rightY - y, rightX - x) * 180 / Math.PI) });
      } finally { surface.width = surface.height = patch.width = patch.height = 0; }
    }
    return painted;
  } finally { artwork.canvas.width = artwork.canvas.height = 0; }
}

function spanColor(first: PdfTextSpan) {
  return `rgb(${rgb(first.textColor ?? black).map((color) => Math.round(color)).join(",")})`;
}
