import { PDFDocument } from "pdf-lib";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { documentKind } from "./document-session";
import { openPdf } from "./document-text";
import { renderPdfCanvas } from "./pdf-word-positioned";

export type PageProgress = (completed: number, total: number) => void;

export async function rasterizePdf(document: PDFDocumentProxy, progress?: PageProgress, signal?: AbortSignal) {
  const output = await PDFDocument.create();
  output.setTitle("Scanned PDF");
  for (let number = 1; number <= document.numPages; number++) {
    signal?.throwIfAborted();
    const page = await document.getPage(number);
    try {
      const { width, height } = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: Math.min(3.5, 3200 / Math.max(width, height)) });
      const { canvas } = await renderPdfCanvas(page, viewport, signal);
      try {
        const image = await output.embedPng(canvas.toDataURL("image/png"));
        output.addPage([width, height]).drawImage(image, { x: 0, y: 0, width, height });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
      }
    } finally {
      page.cleanup();
    }
    progress?.(number, document.numPages);
  }
  return new Blob([Uint8Array.from(await output.save()).buffer], { type: "application/pdf" });
}

export async function createScannedPdf(pdf: File, progress?: PageProgress, signal?: AbortSignal) {
  const task = await openPdf(pdf);
  try {
    return await rasterizePdf(await task.promise, progress, signal);
  } finally {
    await task.destroy();
  }
}

export async function scanDocument(file: File, progress?: PageProgress, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const kind = documentKind(file.name);
  if (!kind) throw new Error("Choose a Word .docx or PDF file.");
  const fileName = `${file.name.replace(/(?:-scanned)?\.(?:docx|pdf)$/i, "")}-scanned.pdf`;
  if (kind === "pdf") return { blob: await createScannedPdf(file, progress, signal), fileName };
  const { wordToPdf } = await import("./word-to-pdf");
  return { blob: await wordToPdf(file, false, progress, signal), fileName };
}
