"use client";

import { useEffect, useRef, useState } from "react";
import { DocxDocumentPreview } from "./docx-preview";
import type { StatementSnapshot } from "./lib/sample-statement";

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

type Prepared = { snapshot: StatementSnapshot; source: File | null; format: "docx" | "pdf"; blob: Blob; fileName: string; url: string };

function SampleExportPreview({ output }: { output: Prepared }) {
  return (
    <section className="document-preview-card conversion-preview" aria-label="Sample statement document preview">
      <div className="document-preview-header">
        <div><span className="preview-file-type">{output.format.toUpperCase()}</span><div><strong>{output.fileName}</strong><small>Preview and download use the same prepared file.</small></div></div>
        <a className="primary-button statement-download" href={output.url} download={output.fileName}>Download sample {output.format.toUpperCase()}</a>
      </div>
      <div className="document-preview-body">
        {output.format === "docx" ? <DocxDocumentPreview blob={output.blob} /> : <iframe className="pdf-preview" title="Sample statement PDF" src={`${output.url}#toolbar=0&view=FitH`} />}
      </div>
    </section>
  );
}

export function SampleStatementExport({ snapshot, file }: { snapshot: StatementSnapshot | null; file: File | null }) {
  const [format, setFormat] = useState<Prepared["format"]>("docx");
  const [prepared, setPrepared] = useState<Prepared | null>(null);
  const [pending, setPending] = useState(false);
  const mounted = useRef(false);
  const [failure, setFailure] = useState<{ message: string; snapshot: StatementSnapshot; format: Prepared["format"]; file: File | null } | null>(null);
  const output = prepared?.snapshot === snapshot && prepared.source === file && prepared.format === format ? prepared : null;
  const error = failure?.snapshot === snapshot && failure.file === file && failure.format === format ? failure.message : "";
  useEffect(() => {
    mounted.current = true;
    return () => { mounted.current = false; };
  }, []);
  useEffect(() => () => { if (prepared) URL.revokeObjectURL(prepared.url); }, [prepared]);

  async function prepare() {
    if (!snapshot || pending) return;
    setPending(true);
    setPrepared(null);
    setFailure(null);
    try {
      const result = format === "docx"
        ? await (await loadWordExporter()).createSampleStatementWord(snapshot, file ?? undefined)
        : await (await import("./lib/sample-statement-pdf")).createSampleStatementPdf(snapshot);
      if (mounted.current) setPrepared({ ...result, url: URL.createObjectURL(result.blob), snapshot, source: file, format });
    } catch (error) {
      setFailure({ message: error instanceof Error ? error.message : "The sample statement could not be exported.", snapshot, format, file });
    } finally {
      setPending(false);
    }
  }

  return (
    <section className="sample-template" aria-label="Export sample statement">
      <article className="panel mock-table sample-template-controls">
        <div className="mock-table-heading"><div><h2>Export sample statement</h2>
          <p>{file ? "DOCX uses your Word template. PDF uses the DateShift statement layout." : "Prepare a Word or PDF copy. Each page has a visible SAMPLE footer."}</p></div></div>
        <div className="sample-template-fields">
          <label className="mock-field"><span>Export format</span><select value={format} onChange={(event) => setFormat(event.currentTarget.value as Prepared["format"])}>
            <option value="docx">Word (.docx)</option><option value="pdf">PDF (.pdf)</option>
          </select></label>
          <button type="button" className="primary-button" disabled={!snapshot || pending} onClick={() => void prepare()}>{pending ? "Preparing sample…" : `Prepare sample ${format.toUpperCase()}`}</button>
        </div>
        {error && <p className="notice" role="alert">{error}</p>}
      </article>
      {output && <SampleExportPreview key={output.fileName} output={output} />}
    </section>
  );
}
