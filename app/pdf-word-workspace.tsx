"use client";

import { useCallback, useMemo, useRef, useState } from "react";
import { ContinueWithPreview, DownloadPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument, useReportWorkingPreview, type PreviewProgress } from "./live-document-preview";
import { documentKind, type ContinueWithDocument, type ReportWorkingPreview } from "./lib/document-session";
import type { ConvertedWord, WordConversionMode } from "./lib/pdf-to-word";
export function PdfWordWorkspace({ initialFile = null, onFile, onContinue, onWorkingPreview }: {
  initialFile?: File | null; onFile?: (file: File) => void; onContinue?: ContinueWithDocument; onWorkingPreview?: ReportWorkingPreview;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState(initialFile && documentKind(initialFile.name) === "pdf" ? initialFile : null);
  const [mode, setMode] = useState<WordConversionMode>("editable");
  const [error, setError] = useState("");

  function chooseFile(nextFile: File) {
    if (!/\.pdf$/i.test(nextFile.name) || nextFile.size > 25 * 1024 * 1024) {
      setError("Choose a PDF file up to 25 MB.");
      return;
    }
    if (onFile) { onFile(nextFile); return; }
    setFile(nextFile);
    setError("");
  }

  const convert = useCallback(async (signal: AbortSignal, progress: PreviewProgress): Promise<ConvertedWord> => {
    if (!file) throw new Error("Choose a PDF file first.");
    progress("Opening the PDF…");
    try {
      const { convertPdfToWord } = await import("./lib/pdf-to-word");
      return await convertPdfToWord(file, mode, (done, total) => {
        progress(done === total ? "Building the Word file…" : `Converted ${done} of ${total} PDF pages…`);
      }, signal);
    } catch (failure) {
      throw new Error(failure instanceof Error && failure.name === "PasswordException"
          ? "This PDF is password-protected. Choose an unlocked copy."
          : "This PDF could not be converted. Try a different PDF or change the conversion format.");
    }
  }, [file, mode]);
  const scope = useMemo(() => ({ file, mode }), [file, mode]);
  const live = useLiveDocument(file ? convert : null, scope);
  useReportWorkingPreview(onWorkingPreview, Boolean(file), live.current, live.error);
  const download = <DownloadPreview file={live.current} label="Download Word file" />;

  return (
    <section className="pdf-word-workspace" aria-label="PDF to Word conversion">
      <LivePreviewLayout preview={<LiveDocumentPreview {...live}
        original={file && { blob: file, fileName: file.name }} empty="Choose a PDF to preview the Word conversion."
        note="The Word preview updates when you choose a conversion format."
        actions={<>{download}<ContinueWithPreview file={live.current} onContinue={onContinue} /></>} />}>
      <div className="workspace-grid">
        <article className="panel pdf-word-panel">
          <h2>Choose a PDF</h2>
          <p>PDF files up to 25 MB</p>
          <input ref={inputRef} type="file" accept=".pdf,application/pdf" hidden onChange={(event) => {
            const selected = event.currentTarget.files?.[0];
            event.currentTarget.value = "";
            if (selected) chooseFile(selected);
          }} />
          <button type="button" className={`dropzone ${file ? "has-file" : ""}`} onClick={() => inputRef.current?.click()}
            onDragOver={(event) => event.preventDefault()}
            onDrop={(event) => {
              event.preventDefault();
              const dropped = event.dataTransfer.files[0];
              if (dropped) chooseFile(dropped);
            }}>
            <span className="file-icon" aria-hidden="true"><i>{file ? "✓" : "+"}</i></span>
            <strong>{file ? file.name : "Drop a PDF here"}</strong>
            <small>{file ? "Choose a different file" : "or browse your files"}</small>
          </button>
        </article>
        <article className="panel pdf-word-panel" id="how-it-works">
          <fieldset className="conversion-formats">
            <legend>Choose a Word format</legend>
            <label>
              <input type="radio" name="wordFormat" checked={mode === "editable"} onChange={() => setMode("editable")} />
              <strong>Editable text with original layout</strong>
              <small>Keep the page artwork, fonts, and editable text in place. Scanned pages stay as images.</small>
            </label>
            <label>
              <input type="radio" name="wordFormat" checked={mode === "reflow"} onChange={() => setMode("reflow")} />
              <strong>Editable paragraphs and tables</strong>
              <small>Rebuild text and simple tables as regular Word content. This can change the layout.</small>
            </label>
            <label>
              <input type="radio" name="wordFormat" checked={mode === "layout"} onChange={() => setMode("layout")} />
              <strong>Page images</strong>
              <small>Include each page as an image. Works for scans and keeps the page appearance.</small>
            </label>
          </fieldset>
          {mode !== "layout" && <p className="muted">Word can substitute a font if the PDF cannot provide an embeddable copy and the font is missing on your device.</p>}
          {download}
          {error && <p className="notice" role="alert">{error}</p>}
        </article>
      </div>
      </LivePreviewLayout>
    </section>
  );
}
