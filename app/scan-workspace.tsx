"use client";

import { useCallback, useRef, useState } from "react";
import { documentKind, type ContinueWithDocument } from "./lib/document-session";
import { ContinueWithPreview, DownloadPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument, type PreviewProgress } from "./live-document-preview";

export function ScanWorkspace({ initialFile, onFile, onContinue }: {
  initialFile: File | null; onFile: (file: File) => void; onContinue: ContinueWithDocument;
}) {
  const input = useRef<HTMLInputElement>(null);
  const [error, setError] = useState("");

  function choose(file: File | undefined) {
    if (!file) return;
    if (!documentKind(file.name) || file.size > 25 * 1024 * 1024) {
      setError("Choose a Word .docx or PDF file up to 25 MB.");
      return;
    }
    setError("");
    onFile(file);
  }

  const prepare = useCallback(async (signal: AbortSignal, progress: PreviewProgress) => {
    if (!initialFile) throw new Error("Choose a document first.");
    progress("Opening the document…");
    try {
      const { scanDocument } = await import("./lib/scanned-pdf");
      return await scanDocument(initialFile, (done, total) => {
        progress(done === total ? "Building the scanned PDF…" : `Scanned ${done} of ${total} pages…`);
      }, signal);
    } catch (failure) {
      if (failure instanceof Error && failure.name === "PasswordException") {
        throw new Error("This PDF is password-protected. Choose an unlocked copy.");
      }
      throw new Error("This file could not be converted to a scanned PDF. Check that it opens, then try again.");
    }
  }, [initialFile]);
  const live = useLiveDocument(initialFile ? prepare : null, initialFile);

  return <section aria-label="Scan document">
    <LivePreviewLayout className="live-home-layout" preview={<LiveDocumentPreview {...live}
      original={initialFile && { blob: initialFile, fileName: initialFile.name }} empty="Choose a document to preview its scanned pages."
      note="The preview and download use the same scanned PDF. Other tools automatically retain your editable working document. Use this version in other tools to continue with the scanned PDF itself."
      actions={<><DownloadPreview file={live.current} label="Download scanned PDF" /><ContinueWithPreview file={live.current} onContinue={onContinue} /></>} />}>
      <article className="panel pdf-word-panel" id="how-it-works">
        <h2>Choose a Word or PDF file</h2>
        <p>DOCX or PDF, up to 25 MB. Conversion runs in your browser.</p>
        <input ref={input} type="file" aria-label="Word or PDF to scan" accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" hidden
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = "";
            choose(file);
          }} />
        <button type="button" className={`dropzone ${initialFile ? "has-file" : ""}`} onClick={() => input.current?.click()}
          onDragOver={(event) => event.preventDefault()}
          onDrop={(event) => { event.preventDefault(); choose(event.dataTransfer.files[0]); }}>
          <span className="file-icon" aria-hidden="true"><i>{initialFile ? "✓" : "+"}</i></span>
          <strong>{initialFile ? initialFile.name : "Drop a Word or PDF file here"}</strong>
          <small>{initialFile ? "Choose a different file" : "or browse your files"}</small>
        </button>
        {error && <p className="notice" role="alert">{error}</p>}
      </article>
    </LivePreviewLayout>
  </section>;
}
