"use client";

import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { workingPreview, type ReportWorkingPreview } from "./lib/document-session";
import { DocxDocumentPreview } from "./docx-preview";
import { selectLivePreview, type PreviewResult } from "./lib/live-preview-state";

export type PreviewFile = { blob: Blob; fileName: string };
export type PreviewProgress = (message: string) => void;
type Prepare<T> = (signal: AbortSignal, progress: PreviewProgress) => Promise<T>;

/**
 * Keep a previous result on screen only for the same source/format, but never
 * expose it as the current download after the inputs change.
 */
export function useLiveDocument<T extends PreviewFile>(prepare: Prepare<T> | null, scope: unknown, wait = 420) {
  const [success, setSuccess] = useState<PreviewResult<Prepare<T>, T> | null>(null);
  const [failure, setFailure] = useState<{ request: Prepare<T>; message: string } | null>(null);
  const [status, setStatus] = useState<{ request: Prepare<T>; message: string } | null>(null);
  const [retryCount, setRetryCount] = useState(0);
  useEffect(() => {
    if (!prepare) return;
    const controller = new AbortController();
    const { signal } = controller;
    const timer = window.setTimeout(async () => {
      try {
        const file = await prepare(signal, (message) => { if (!signal.aborted) setStatus({ request: prepare, message }); });
        if (!signal.aborted) {
          setFailure(null);
          setSuccess({ request: prepare, scope, file });
        }
      } catch (error) {
        if (!signal.aborted) setFailure({ request: prepare, message: error instanceof Error ? error.message : "The preview could not be generated." });
      }
    }, wait);
    return () => { window.clearTimeout(timer); controller.abort(); };
  }, [prepare, scope, wait, retryCount]);
  const { current, file } = selectLivePreview(success, prepare, scope);
  const error = prepare && failure?.request === prepare ? failure.message : "";
  return {
    current, file, error, pending: Boolean(prepare && !current && !error),
    progress: prepare && status?.request === prepare ? status.message : "",
    retry: () => { setFailure(null); setRetryCount((count) => count + 1); },
  };
}

// Register the latest prepared result before another tool can replace this workspace.
export function useReportWorkingPreview(report: ReportWorkingPreview | undefined, enabled: boolean, current: PreviewFile | null, error = "", fromActiveFile = true) {
  useLayoutEffect(() => {
    report?.(workingPreview(enabled, current, error, fromActiveFile));
  }, [report, enabled, current, error, fromActiveFile]);
}

function useBlobUrl(blob?: Blob) {
  const [entry, setEntry] = useState<{ blob: Blob; url: string } | null>(null);
  useEffect(() => {
    if (!blob) return;
    const url = URL.createObjectURL(blob);
    // eslint-disable-next-line react-hooks/set-state-in-effect -- Create and revoke the browser resource with its source blob.
    setEntry({ blob, url });
    return () => URL.revokeObjectURL(url);
  }, [blob]);
  return entry?.blob === blob ? entry?.url : undefined;
}

function FitWordPreview({ blob }: { blob: Blob }) {
  const host = useRef<HTMLDivElement>(null);
  const inner = useRef<HTMLDivElement>(null);
  const [actualSize, setActualSize] = useState(false);
  useEffect(() => {
    const frame = host.current;
    const word = inner.current;
    if (!frame || !word) return;
    const fit = () => {
      const pages = word.querySelectorAll<HTMLElement>("section.docx, .positioned-word-page");
      // offsetWidth is in the document's unzoomed layout coordinates.
      const width = Array.from(pages).reduce((maximum, page) => Math.max(maximum, page.offsetWidth), 0);
      word.style.zoom = String(actualSize || !width ? 1 : Math.min(1, Math.max(.25, frame.clientWidth / width)));
    };
    const resize = new ResizeObserver(fit);
    resize.observe(frame);
    const render = new MutationObserver(fit);
    render.observe(word, { childList: true, subtree: true });
    fit();
    return () => { resize.disconnect(); render.disconnect(); };
  }, [actualSize]);
  return <div className="live-preview-word" ref={host}>
    <div className="live-preview-zoom"><button type="button" className="secondary-button" aria-pressed={actualSize}
      onClick={() => setActualSize((enabled) => !enabled)}>{actualSize ? "Fit width" : "Actual size"}</button></div>
    <div ref={inner}><DocxDocumentPreview blob={blob} /></div>
  </div>;
}

export function LivePreviewLayout({ children, preview, className = "" }: { children: ReactNode; preview: ReactNode; className?: string }) {
  return <div className={`live-preview-layout ${className}`}>
    <a className="live-preview-jump secondary-button" href="#live-document-preview">View live preview</a>
    <div className="live-preview-controls">{children}</div>
    <div className="live-preview-aside">{preview}</div>
  </div>;
}

export function LiveDocumentPreview({
  file, original, pending, progress, error, retry, empty = "Add a document to see its preview.", note, actions, pdfPage,
}: {
  file?: PreviewFile | null; original?: PreviewFile | null; pending?: boolean; progress?: string; error?: string;
  retry?: () => void; empty?: string; note?: string; actions?: ReactNode; pdfPage?: number;
}) {
  const shown = file ?? original;
  const pdf = Boolean(shown && /\.pdf$/i.test(shown.fileName));
  const pdfUrl = useBlobUrl(pdf ? shown?.blob : undefined);
  const label = pending ? (progress || "Updating preview…") : error ? "Preview needs attention" : file ? "Up to date" : original ? "Original document" : "Waiting for a document";
  return <section className="document-preview-card live-document-preview" id="live-document-preview" aria-label="Live document preview">
    <div className="document-preview-header">
      <div>
        {shown && <span className="preview-file-type">{pdf ? "PDF" : "DOCX"}</span>}
        <div><strong>Live document preview</strong><small title={shown?.fileName}>{shown?.fileName ?? "Changes appear automatically"}</small></div>
      </div>
      {pdfUrl && (!pending || !file) && <a className="live-preview-open" href={pdfUrl} target="_blank" rel="noreferrer">Open PDF</a>}
    </div>
    <div className="live-preview-status" role="status">{label}{pending && file ? " Showing the previous preview." : pending && original ? " Showing the original." : ""}</div>
    {error && <p className="notice live-preview-error" role="alert">{error} {retry && <button type="button" className="secondary-button" onClick={retry}>Retry preview</button>}</p>}
    <div className="document-preview-body">
      {shown ? (pdf
        ? pdfUrl && <iframe className="pdf-preview" src={`${pdfUrl}#${pdfPage ? `page=${pdfPage}&` : ""}toolbar=0&navpanes=0&view=FitH`} title="Live PDF preview" />
        : <FitWordPreview blob={shown.blob} />)
        : <div className="preview-empty"><p>{pending ? "Preparing your document. This can take a moment for large files." : empty}</p></div>}
    </div>
    {(note || actions) && <div className="live-preview-footer">{note && <small>{note}</small>}{actions}</div>}
  </section>;
}

export function DownloadPreview({ file, label, variant = "primary", onDownload }: { file: PreviewFile | null; label: string; variant?: "primary" | "secondary"; onDownload?: () => void }) {
  const url = useBlobUrl(file?.blob);
  const className = `${variant}-button`;
  return url && file ? <a className={className} href={url} download={file.fileName} onClick={onDownload}>{label}</a>
    : <button className={className} type="button" disabled>{label}</button>;
}

export function ContinueWithPreview({ file, onContinue }: { file: PreviewFile | null; onContinue?: (file: PreviewFile) => void }) {
  if (!onContinue) return null;
  return <button className="secondary-button" type="button" disabled={!file} onClick={() => { if (file) onContinue(file); }}>
    Use this version in other tools
  </button>;
}
