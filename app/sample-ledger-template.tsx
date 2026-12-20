"use client";

import { useCallback, useMemo, useState, type ReactNode } from "react";
import { ContinueWithPreview, DownloadPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument, useReportWorkingPreview, type PreviewProgress } from "./live-document-preview";
import type { ContinueWithDocument, ReportWorkingPreview } from "./lib/document-session";
import type { ReportingTime, StatementProfile, StatementSettings, StatementSnapshot } from "./lib/sample-statement";
import type { FieldEdit, StatementFieldReviewState } from "./lib/statement-fields";
import { saveStatementAs, statementSaveFormats, type StatementFile, type StatementSaveFormat } from "./lib/statement-save-format";
import type { UploadedStatement } from "./lib/uploaded-statement-source";

export async function loadWordExporter() {
  try {
    return await import("./lib/mock-ledger-docx");
  } catch (failure) {
    if (import.meta.env.DEV) throw failure;
    // Older tabs can reference an exporter chunk replaced by a Pages deployment.
    const url = new URL(`${import.meta.env.BASE_URL}_next/static/chunks/mock-ledger-current.js`, window.location.origin);
    url.searchParams.set("retry", String(Date.now()));
    try {
      return await import(/* @vite-ignore */ url.href) as typeof import("./lib/mock-ledger-docx");
    } catch {
      throw new Error("The Word exporter couldn’t load. Reload DateShift, then choose the Word template again.");
    }
  }
}

export type UploadedExport = {
  source: UploadedStatement; edits: Record<string, FieldEdit>; profile: StatementProfile; reporting: ReportingTime; settings: StatementSettings;
};
export function SampleStatementExport({ snapshot, file, uploaded, templateReview, sourcePreview, onContinue, onWorkingPreview, changed, disabled, disabledReason, children }: {
  snapshot: StatementSnapshot | null; file: File | null; uploaded?: UploadedExport; sourcePreview?: File | null;
  templateReview?: StatementFieldReviewState;
  onContinue?: (preview: Parameters<ContinueWithDocument>[0], fromActiveFile: boolean) => void;
  onWorkingPreview?: ReportWorkingPreview; changed?: boolean; disabled?: boolean; disabledReason?: string; children: ReactNode;
}) {
  const [downloaded, setDownloaded] = useState(false);
  const [selectedFormat, setFormat] = useState<StatementSaveFormat | null>(null);
  const format = selectedFormat ?? uploaded?.source.kind ?? (sourcePreview && /\.pdf$/i.test(sourcePreview.name) ? "pdf" : "docx");
  const formatInfo = statementSaveFormats[format];
  const prepare = useCallback(async (signal: AbortSignal, progress: PreviewProgress): Promise<StatementFile & { native: StatementFile }> => {
    const onProgress = (completed: number, total: number) => progress(`Preparing pages: ${completed} of ${total}…`);
    if (uploaded) {
      const { exportUploadedStatement, planUploadedStatement } = await import("./lib/uploaded-statement-export");
      const native = await exportUploadedStatement(planUploadedStatement(uploaded.source, uploaded.edits, uploaded.profile, uploaded.reporting, uploaded.settings, snapshot), undefined, signal);
      signal.throwIfAborted();
      return { ...await saveStatementAs(native, uploaded.source.kind, format, onProgress, signal), native };
    }
    if (file || format === "docx") {
      const native = await (await loadWordExporter()).createSampleStatementWord(snapshot!, file ?? undefined, templateReview);
      signal.throwIfAborted();
      return { ...await saveStatementAs(native, "docx", format, onProgress, signal), native };
    }
    const native = await (await import("./lib/sample-statement-pdf")).createSampleStatementPdf(snapshot!);
    signal.throwIfAborted();
    return { ...await saveStatementAs(native, "pdf", format, onProgress, signal), native };
  }, [uploaded, snapshot, file, format, templateReview]);
  const originalFile = uploaded?.source.file ?? sourcePreview ?? file;
  const scope = useMemo(() => ({ source: originalFile, format }), [originalFile, format]);
  const live = useLiveDocument(!disabled && (uploaded || snapshot) ? prepare : null, scope);
  useReportWorkingPreview(onWorkingPreview, Boolean(changed || downloaded), live.current?.native ?? null,
    disabledReason || live.error, Boolean(uploaded || file));
  const download = <DownloadPreview file={live.current} label={`Download sample ${formatInfo.label}`} onDownload={() => setDownloaded(true)} />;
  const continueAction = <ContinueWithPreview file={live.current?.native ?? null}
    onContinue={onContinue && ((output) => onContinue(output, Boolean(uploaded || file)))} />;
  return (
    <LivePreviewLayout preview={<LiveDocumentPreview {...live}
      original={originalFile && { blob: originalFile, fileName: originalFile.name }}
      error={disabledReason || live.error} retry={live.error ? live.retry : undefined}
      empty="Choose a statement to see the original and watch approved edits appear here."
      note="Preview and download match. To continue editing, DateShift keeps the native-format copy, even when you export as Scanned PDF."
      actions={<>{download}{continueAction}</>} />}>
      {children}
      <section className="sample-template" aria-label="Export sample statement">
      <article className="panel mock-table sample-template-controls">
        <div className="mock-table-heading"><div><h2>Export sample statement</h2>
          <p>Choose a format to update the live preview before downloading.</p></div></div>
        <div className="sample-template-fields">
          <label className="mock-field statement-export-format"><span>Save as</span><select value={format} onChange={(event) => setFormat(event.currentTarget.value as StatementSaveFormat)}>
            {(Object.entries(statementSaveFormats)).map(([value, info]) => <option key={value} value={value}>{info.option}</option>)}
          </select></label>
          {download}
        </div>
        <p className="statement-export-note">{formatInfo.note} {(uploaded?.source.kind === "docx" || file) && format !== "docx"
          ? "Complex Word files may paginate differently in the browser." : ""}</p>
      </article>
      </section>
    </LivePreviewLayout>
  );
}
