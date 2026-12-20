import type { PageProgress } from "./scanned-pdf";

export const statementSaveFormats = {
  pdf: { label: "PDF", option: "PDF (.pdf)", note: "Standard PDF with selectable text where available." },
  docx: { label: "Word", option: "Word (.docx)", note: "Editable Word document. Pages without selectable text may remain images." },
  "scanned-pdf": { label: "Scanned PDF", option: "Scanned PDF (.pdf)", note: "Image-only PDF. Text isn’t selectable or searchable." },
} as const;

export type StatementSaveFormat = keyof typeof statementSaveFormats;
export type StatementFile = { blob: Blob; fileName: string };

export async function saveStatementAs(
  prepared: StatementFile, source: "docx" | "pdf", format: StatementSaveFormat, progress?: PageProgress, signal?: AbortSignal,
): Promise<StatementFile> {
  signal?.throwIfAborted();
  if (source === format) return prepared;
  const name = prepared.fileName.replace(/(?:-SAMPLE)?\.(docx|pdf)$/i, "");
  if (format === "scanned-pdf") {
    const { scanDocument } = await import("./scanned-pdf");
    return scanDocument(new File([prepared.blob], `${name}-SAMPLE.${source}`, { type: prepared.blob.type }), progress, signal);
  }
  if (source === "docx") {
    const { wordToPdf } = await import("./word-to-pdf");
    return { blob: await wordToPdf(prepared.blob, true, progress, signal), fileName: `${name}-SAMPLE.pdf` };
  }
  const input = new File([prepared.blob], prepared.fileName, { type: "application/pdf" });
  const { convertPdfToWord } = await import("./pdf-to-word");
  return convertPdfToWord(input, "editable", progress, signal);
}
