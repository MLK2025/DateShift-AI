import type { DocumentExtraction, PdfTextSpan } from "./document-text";
import type { OcrFontFamily } from "./ocr-font";
import type { PdfStatementChange } from "./uploaded-statement-pdf";

export type ScannedTextRegion = { id: string; page: number; original: string; spans: PdfTextSpan[]; confidence?: number };
export type ScanAlignment = "auto" | "left" | "center" | "right";
export type ScanBounds = { left: number; top: number; right: number; bottom: number };
export type ScannedTextEdit = { value?: string; approved?: boolean; family?: OcrFontFamily | "auto"; emphasis?: "auto" | "regular" | "bold" | "italic" | "bold-italic";
  alignment?: ScanAlignment };

/** Coordinates in the displayed page, shared by the selection overlay and the patch exporter. */
export function scanSpanBounds(span: PdfTextSpan, pageHeight: number): ScanBounds {
  const point = span.layout ?? span;
  const angle = point.rotation * Math.PI / 180;
  const above = span.ocr?.above ?? span.height * .82;
  const below = span.ocr?.below ?? span.height * .24;
  const corners = [0, span.width].flatMap((advance) => [-above, below].map((vertical) => ({
    x: point.x + Math.cos(angle) * advance + Math.sin(angle) * vertical,
    y: pageHeight - point.y - Math.sin(angle) * advance + Math.cos(angle) * vertical,
  })));
  return { left: Math.min(...corners.map((corner) => corner.x)), right: Math.max(...corners.map((corner) => corner.x)),
    top: Math.min(...corners.map((corner) => corner.y)), bottom: Math.max(...corners.map((corner) => corner.y)) };
}

export function scanRegionBounds(spans: PdfTextSpan[], pageHeight: number): ScanBounds {
  const boxes = spans.map((span) => scanSpanBounds(span, pageHeight));
  return { left: Math.min(...boxes.map((box) => box.left)), right: Math.max(...boxes.map((box) => box.right)),
    top: Math.min(...boxes.map((box) => box.top)), bottom: Math.max(...boxes.map((box) => box.bottom)) };
}

export function resolveScanAlignment(alignment: ScanAlignment | undefined, selected: PdfTextSpan[], source: PdfTextSpan[], pageWidth: number, pageHeight: number): Exclude<ScanAlignment, "auto"> {
  if (alignment && alignment !== "auto") return alignment;
  const box = scanRegionBounds(selected, pageHeight);
  const height = Math.max(1, box.bottom - box.top);
  const tolerance = Math.max(1.5, Math.min(5, height * .25));
  const center = (box.left + box.right) / 2;
  const baseline = (selected[0].layout ?? selected[0]).y;
  const included = new Set(selected);
  const others = source.filter((span) => span.pageNumber === selected[0].pageNumber && !included.has(span) && !isSampleFooter(span))
    .map((span) => ({ box: scanSpanBounds(span, pageHeight), baseline: (span.layout ?? span).y }));
  if (others.some((other) => Math.abs(other.baseline - baseline) <= tolerance
    && Math.max(other.box.left - box.right, box.left - other.box.right, 0) <= height * .7)) return "left";
  const scores = { left: 0, center: 0, right: 0 };
  for (const other of others) {
    const drop = Math.abs(other.baseline - baseline);
    if (drop <= tolerance || drop > height * 10) continue;
    const left = Math.abs(other.box.left - box.left), right = Math.abs(other.box.right - box.right);
    const middle = Math.abs((other.box.left + other.box.right) / 2 - center);
    if (left <= tolerance && right > tolerance) scores.left++;
    if (right <= tolerance && left > tolerance) scores.right++;
    if (middle <= tolerance && left > tolerance && right > tolerance) scores.center++;
  }
  if (scores.right > Math.max(scores.left, scores.center)) return "right";
  if (scores.center > Math.max(scores.left, scores.right) || Math.abs(center - pageWidth / 2) <= Math.max(tolerance, pageWidth * .008)) return "center";
  if (!scores.left && /^(?:[₵$€£]|[A-Z]{3}\s+)?[+-]?\(?[\d,.]+\)?$/.test(selected.map(({ text }) => text).join(" ").trim())) return "right";
  return "left";
}

export function isSampleFooter(span: PdfTextSpan) {
  return /^SAMPLE$/i.test(span.text.trim()) && (span.layout ?? span).y < 60 * Math.max(1, (span.pageHeight ?? 792) / 792);
}

function connected(left: PdfTextSpan, right: PdfTextSpan) {
  const a = left.layout ?? left;
  const b = right.layout ?? right;
  const gap = b.x - (a.x + left.width);
  return left.pageNumber === right.pageNumber && Math.abs(a.rotation) < 1 && Math.abs(b.rotation) < 1
    && Math.abs(a.y - b.y) <= (left.ocr && right.ocr ? 3.5 : 2)
    && gap >= -2 && gap <= Math.max(5, left.height * .85)
    && Math.abs(left.height - right.height) <= Math.max(left.height, right.height) * .35
    && left.fontName === right.fontName && left.fontFamily === right.fontFamily && left.bold === right.bold && left.italic === right.italic;
}

export function scannedTextRegions(extraction: DocumentExtraction) {
  const groups: PdfTextSpan[][] = [];
  for (const span of extraction.pdfSpans) {
    if (!span.text.trim() || isSampleFooter(span)) continue;
    const group = groups.at(-1);
    if (group && connected(group.at(-1)!, span) && span.end - group[0].start <= 240
        && /^\s*$/.test(extraction.text.slice(group.at(-1)!.end, span.start))) group.push(span);
    else groups.push([span]);
  }
  return groups.map((spans) => makeScanRegion(extraction.text, spans));
}

function makeScanRegion(text: string, spans: PdfTextSpan[]): ScannedTextRegion {
  const first = spans[0], last = spans.at(-1)!;
  const confidence = spans.flatMap((span) => span.ocr ? [span.ocr.confidence] : []);
  return { id: `${first.pageNumber}:${first.start}:${last.end}`, page: first.pageNumber, spans,
    original: text.slice(first.start, last.end), confidence: confidence.length ? Math.min(...confidence) : undefined };
}

export function selectScanWords(extraction: DocumentExtraction, region: ScannedTextRegion, first: number, last: number) {
  const start = Math.max(0, Math.min(first, last));
  const end = Math.min(region.spans.length - 1, Math.max(first, last));
  return makeScanRegion(extraction.text, region.spans.slice(start, end + 1));
}

/** Limit a replacement to the words that actually changed, including inserted text. */
function changedSpanRegion(region: ScannedTextRegion, updated: string) {
  const { spans, original } = region;
  let prefix = 0, suffix = 0;
  while (prefix < Math.min(original.length, updated.length) && original[prefix] === updated[prefix]) prefix++;
  while (suffix < Math.min(original.length, updated.length) - prefix && original.at(-suffix - 1) === updated.at(-suffix - 1)) suffix++;
  const offset = spans[0].start;
  const first = spans.findIndex((span) => span.end > offset + prefix);
  const start = first < 0 ? spans.length - 1 : first;
  const last = spans.findLastIndex((span) => span.start < offset + original.length - suffix);
  const from = spans[start].start - offset;
  const to = spans[Math.max(start, last)].end - offset;
  return { start: offset + from, original: original.slice(from, to), updated: updated.slice(from, updated.length - (original.length - to)) };
}

export function scannedTextChanges(regions: ScannedTextRegion[], edits: Record<string, ScannedTextEdit>) {
  const changes: PdfStatementChange[] = [];
  for (const region of regions) {
    const edit = edits[region.id];
    if (!edit?.approved || edit.value === undefined || edit.value === region.original) continue;
    if (/\r|\n/.test(edit.value)) throw new Error("Keep each text replacement on one line.");
    const emphasis = edit.emphasis && edit.emphasis !== "auto" ? edit.emphasis : undefined;
    changes.push({ ...changedSpanRegion(region, edit.value), metadata: true, scannedStyle: {
      family: edit.family === "auto" ? undefined : edit.family,
      bold: emphasis ? emphasis.includes("bold") : undefined,
      italic: emphasis ? emphasis.includes("italic") : undefined,
      ...(edit.alignment && edit.alignment !== "auto" ? { alignment: edit.alignment } : {}),
    } });
  }
  return changes;
}
