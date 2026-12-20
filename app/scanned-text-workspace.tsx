"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { documentKind, type ContinueWithDocument, type ReportWorkingPreview } from "./lib/document-session";
import type { DocumentExtraction } from "./lib/document-text";
import { ocrFontFamilies } from "./lib/ocr-font";
import { scannedTextChanges, scannedTextRegions, selectScanWords, type ScannedTextEdit, type ScannedTextRegion } from "./lib/scanned-text";
import { ContinueWithPreview, DownloadPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument, useReportWorkingPreview, type PreviewProgress } from "./live-document-preview";
import { ScanSelectionViewer } from "./scan-selection-viewer";

type Inspection = { source: File; pdf: File; extracted: DocumentExtraction; forceOcr: boolean };

function TextRegionEditor({ region, edit, onEdit, expanded, onLocate }: {
  region: ScannedTextRegion; edit: ScannedTextEdit; onEdit: (change: ScannedTextEdit) => void;
  expanded?: boolean; onLocate?: () => void;
}) {
  const first = region.spans[0];
  const label = `page ${region.page}: ${region.original}`;
  const style = [first.fontName ?? first.fontFamily ?? "Automatic", first.bold && "bold", first.italic && "italic",
    `${(first.ocr?.fontSize ?? first.height).toFixed(1)} pt`].filter(Boolean).join(" · ");
  const original = edit.value ?? region.original;
  return <details className="statement-field-group scan-text-region" open={expanded ? true : undefined}>
    <summary><span><strong>{region.original}</strong><small>{style}</small></span>
      <small>Page {region.page}{region.confidence !== undefined && ` · ${Math.round(region.confidence)}% OCR`}{edit.approved && original !== region.original && " · Approved"}</small></summary>
    <div className="statement-field-group-body">
      <label className="mock-field"><span>Replacement text</span><input value={original} aria-label={`Replacement for ${label}`} data-scan-replacement
        maxLength={Math.max(400, region.original.length)} onChange={(event) => onEdit({ value: event.currentTarget.value, approved: false })} /></label>
      <div className="statement-fields scan-text-fonts">
        <label className="mock-field"><span>Font family</span><select value={edit.family ?? "auto"} aria-label={`Font family for ${label}`}
          onChange={(event) => onEdit({ family: event.currentTarget.value as ScannedTextEdit["family"], approved: false })}>
          <option value="auto">Match detected font</option><option value="sans-serif">Sans-serif (Arial / Helvetica)</option>
          <option value="serif">Serif (Times)</option><option value="monospace">Monospace (Courier)</option>
          <optgroup label="Common installed fonts">{ocrFontFamilies.slice(3).map((family) => <option key={family} value={family}>{family}</option>)}</optgroup>
        </select></label>
        <label className="mock-field"><span>Text style</span><select value={edit.emphasis ?? "auto"} aria-label={`Text style for ${label}`}
          onChange={(event) => onEdit({ emphasis: event.currentTarget.value as ScannedTextEdit["emphasis"], approved: false })}>
          <option value="auto">Match detected style</option><option value="regular">Regular</option><option value="bold">Bold</option>
          <option value="italic">Italic</option><option value="bold-italic">Bold italic</option>
        </select></label>
        <label className="mock-field"><span>Text alignment</span><select value={edit.alignment ?? "auto"} aria-label={`Text alignment for ${label}`}
          onChange={(event) => onEdit({ alignment: event.currentTarget.value as ScannedTextEdit["alignment"], approved: false })}>
          <option value="auto">Match original alignment</option><option value="left">Left edge</option><option value="center">Center</option><option value="right">Right edge</option>
        </select></label>
      </div>
      <div className="statement-field-actions"><label className="statement-check"><input type="checkbox" aria-label={`Approve edit for ${label}`}
        checked={edit.approved ?? false} disabled={original === region.original}
        onChange={(event) => onEdit({ approved: event.currentTarget.checked })} /> Approve replacement</label>
        <button className="secondary-button" type="button" onClick={() => onEdit({ value: region.original, approved: false, family: "auto", emphasis: "auto", alignment: "auto" })}>Reset</button>
        {onLocate && <button className="secondary-button" type="button" onClick={onLocate}>Select on source page</button>}</div>
    </div>
  </details>;
}

export function ScannedTextWorkspace({ initialFile, originalFile, onFile, onContinue, onWorkingPreview }: {
  initialFile: File | null; originalFile: File | null; onFile: (file: File) => void; onContinue: ContinueWithDocument; onWorkingPreview?: ReportWorkingPreview;
}) {
  const input = useRef<HTMLInputElement>(null);
  const [forceOcr, setForceOcr] = useState(true);
  const [inspection, setInspection] = useState<Inspection | null>(null);
  const [progress, setProgress] = useState("");
  const [error, setError] = useState("");
  const [retry, setRetry] = useState(0);
  const [edits, setEdits] = useState<Record<string, ScannedTextEdit>>({});
  const [query, setQuery] = useState("");
  const [page, setPage] = useState("all");
  const [limit, setLimit] = useState(40);
  const [sourcePage, setSourcePage] = useState(1);
  const [selection, setSelection] = useState<{ region: ScannedTextRegion; line: ScannedTextRegion } | null>(null);
  const [customRegions, setCustomRegions] = useState<Record<string, ScannedTextRegion>>({});
  const [selectionError, setSelectionError] = useState("");
  const selectedEditor = useRef<HTMLDivElement>(null);
  const active = inspection?.source === initialFile && inspection.forceOcr === forceOcr ? inspection : null;

  useEffect(() => {
    if (!initialFile) return;
    const controller = new AbortController();
    const { signal } = controller;
    const timer = window.setTimeout(async () => {
      setError("");
      setProgress("Opening document…");
      try {
        const { extractDocument } = await import("./lib/document-text");
        let pdf = initialFile;
        if (documentKind(initialFile.name) === "docx") {
          const { wordToPdf } = await import("./lib/word-to-pdf");
          const rendered = await wordToPdf(initialFile, false, (done, total) => {
            if (!signal.aborted) setProgress(`Rendering Word page ${done} of ${total}…`);
          }, signal);
          pdf = new File([rendered], initialFile.name.replace(/\.docx$/i, ".pdf"), { type: "application/pdf" });
        }
        const extracted = await extractDocument(pdf, { mode: forceOcr ? "all" : "auto", matchFonts: true, signal,
          onProgress: ({ page, pages, stage, fraction }) => {
            if (!signal.aborted) setProgress(stage === "recognizing" ? `Recognizing page ${page} of ${pages} (${Math.round((fraction ?? 0) * 100)}%)…` : `Reading page ${page} of ${pages}…`);
          } });
        if (signal.aborted) return;
        if (!extracted.pdfSpans.length) throw new Error("No readable text was found. Try a sharper, upright scan.");
        setInspection({ source: initialFile, pdf, extracted, forceOcr });
      } catch (failure) {
        if (!signal.aborted) setError(failure instanceof Error && failure.name === "PasswordException" ? "Choose an unlocked PDF."
          : failure instanceof Error ? failure.message : "The document could not be read.");
      } finally { if (!signal.aborted) setProgress(""); }
    }, 0);
    return () => { window.clearTimeout(timer); controller.abort(); };
  }, [initialFile, forceOcr, retry]);

  function choose(file?: File) {
    if (!file) return;
    if (!documentKind(file.name) || file.size > 25 * 1024 * 1024) { setError("Choose a Word .docx or PDF file up to 25 MB."); return; }
    onFile(file);
  }

  const regions = useMemo(() => active ? scannedTextRegions(active.extracted) : [], [active]);
  const regionIds = useMemo(() => new Set(regions.map((region) => region.id)), [regions]);
  const allRegions = useMemo(() => [...regions, ...Object.values(customRegions).filter((region) => !regionIds.has(region.id))], [regions, customRegions, regionIds]);
  // Keep the prepared preview available while an unapproved draft changes.
  const approvedSnapshot = useMemo(() => JSON.stringify(scannedTextChanges(allRegions, edits)), [allRegions, edits]);
  const changes = useMemo(() => JSON.parse(approvedSnapshot) as ReturnType<typeof scannedTextChanges>, [approvedSnapshot]);
  const prepare = useCallback(async (signal: AbortSignal, report: PreviewProgress) => {
    if (!active) throw new Error("Read a document first.");
    report("Applying approved text edits…");
    const { openPdf } = await import("./lib/document-text");
    const { writeUploadedPdf } = await import("./lib/uploaded-statement-pdf");
    const task = await openPdf(active.pdf, { fontExtraProperties: true });
    try {
      const blob = await writeUploadedPdf(active.pdf, await task.promise, active.extracted, changes, signal);
      return { blob, fileName: `${active.source.name.replace(/(?:-SAMPLE)?\.(docx|pdf)$/i, "")}-edited-SAMPLE.pdf` };
    } finally { await task.destroy(); }
  }, [active, changes]);
  const live = useLiveDocument(active && changes.length ? prepare : null, active);
  useReportWorkingPreview(onWorkingPreview, Boolean(active && changes.length), live.current, live.error);
  const filtered = allRegions.filter((region) => region.id !== selection?.region.id && (page === "all" || String(region.page) === page)
    && (!query.trim() || `${region.original} ${edits[region.id]?.value ?? ""}`.toLowerCase().includes(query.trim().toLowerCase())));

  useEffect(() => {
    if (!selection) return;
    const editor = selectedEditor.current;
    editor?.scrollIntoView({ block: "nearest", behavior: "auto" });
    const input = editor?.querySelector<HTMLInputElement>("[data-scan-replacement]");
    input?.focus({ preventScroll: true });
    input?.select();
  }, [selection]);

  function selectWords(line: ScannedTextRegion, first: number, last: number) {
    if (!active) return;
    setSelection({ region: selectScanWords(active.extracted, line, first, last), line });
    setSourcePage(line.page);
    setSelectionError("");
  }

  function locate(region: ScannedTextRegion) {
    const line = regions.find((candidate) => candidate.spans.includes(region.spans[0])) ?? region;
    setSelection({ region, line });
    setSourcePage(region.page);
    setSelectionError("");
  }

  function updateRegion(region: ScannedTextRegion, edit: ScannedTextEdit) {
    if (!regionIds.has(region.id)) setCustomRegions((current) => current[region.id] ? current : { ...current, [region.id]: region });
    const next = { ...edits[region.id], ...edit };
    const change = scannedTextChanges([region], { [region.id]: next })[0];
    const existing = scannedTextChanges(allRegions.filter(({ id }) => id !== region.id), edits);
    if (change && existing.some((entry) => entry.start < change.start + change.original.length && change.start < entry.start + entry.original.length)) {
      setSelectionError("This selection overlaps an approved edit. Unapprove that edit before continuing.");
      next.approved = false;
    } else setSelectionError("");
    setEdits((current) => ({ ...current, [region.id]: next }));
  }

  return <section aria-label="Scanned text editor">
    <LivePreviewLayout className="live-home-layout" preview={<LiveDocumentPreview {...live} pdfPage={sourcePage}
      original={active ? { blob: active.pdf, fileName: active.pdf.name } : initialFile && { blob: initialFile, fileName: initialFile.name }}
      empty="Upload a document and approve a text edit to see the result." note="Edited copies include the visible SAMPLE footer. Image-only PDFs retain their embedded source scan; only the selected visual regions are patched."
      actions={<><DownloadPreview file={live.current} label="Download edited PDF" /><ContinueWithPreview file={live.current} onContinue={onContinue} /></>} />}>
      <article className="panel pdf-word-panel" id="how-it-works">
        <h2>Open a document</h2><p>Word or PDF, up to 25 MB. OCR runs privately in your browser.</p>
        <input ref={input} type="file" aria-label="Word or PDF to edit scanned text" accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" hidden
          onChange={(event) => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; choose(file); }} />
        <button type="button" className={`dropzone ${initialFile ? "has-file" : ""}`} onClick={() => input.current?.click()}
          onDragOver={(event) => event.preventDefault()} onDrop={(event) => { event.preventDefault(); choose(event.dataTransfer.files[0]); }}>
          <span className="file-icon" aria-hidden="true"><i>{initialFile ? "✓" : "+"}</i></span>
          <strong>{initialFile ? initialFile.name : "Drop a Word or PDF file here"}</strong><small>{initialFile ? "Choose a different file" : "or browse your files"}</small>
        </button>
        <label className="statement-check scan-text-toggle"><input type="checkbox" checked={forceOcr} onChange={(event) => {
          setForceOcr(event.currentTarget.checked); setEdits({}); setCustomRegions({}); setSelection(null); setSelectionError(""); setSourcePage(1); setPage("all"); setLimit(40);
        }} /> Run OCR on every page</label>
        <p>Turn this off to use actual text and embedded fonts on searchable PDF pages. Image-only fonts are estimated from printed glyphs. If an installed font is unavailable, the editor uses a similar family.</p>
        {progress && <p role="status">{progress}</p>}
        {error && <div><p className="notice" role="alert">{error}</p>{initialFile && <button type="button" className="secondary-button"
          onClick={() => { setInspection(null); setEdits({}); setCustomRegions({}); setSelection(null); setSelectionError(""); setSourcePage(1); setRetry((value) => value + 1); }}>Retry reading</button>}</div>}
      </article>
      {active && <article className="panel scan-source-panel" aria-label="Original scan selection">
        <div className="mock-table-heading"><div><h2>Select text on the source document</h2><p>Click a word or drag across words on the same line. Use Shift-click to extend a selection.</p></div>
          <DownloadPreview file={originalFile && { blob: originalFile, fileName: originalFile.name }} variant="secondary" label="Download original" /></div>
        <ScanSelectionViewer file={active.pdf} page={sourcePage} onPage={(number) => { setSourcePage(number); setSelection(null); setSelectionError(""); }} regions={regions} selected={selection?.region ?? null}
          changes={changes} onSelect={selectWords} />
        {selection && <div ref={selectedEditor} className="scan-selected-editor" role="region" aria-label="Selected text editor">
          <div className="scan-selected-heading"><strong>Selected text · Page {selection.region.page}</strong>
            <div>{selection.region.id !== selection.line.id && <button type="button" className="secondary-button" onClick={() => selectWords(selection.line, 0, selection.line.spans.length - 1)}>Select entire line</button>}
              <button type="button" className="secondary-button" onClick={() => { setSelection(null); setSelectionError(""); }}>Clear selection</button></div></div>
          <TextRegionEditor key={selection.region.id} region={selection.region} edit={edits[selection.region.id] ?? {}} onEdit={(edit) => updateRegion(selection.region, edit)} expanded />
        </div>}
        {selectionError && <p className="notice" role="alert">{selectionError}</p>}
      </article>}
      {active && <article className="panel mock-table statement-field-review">
        <div className="mock-table-heading"><div><h2>Review detected text</h2><p>Search, open a text region, and approve your replacement. Text fits inside the selected area to protect surrounding characters and scan artwork. The editor matches the estimated font and color.</p></div>
          <span role="status">{changes.length} approved {changes.length === 1 ? "edit" : "edits"}</span></div>
        <div className="scan-text-filters">
          <label className="mock-field"><span>Find text</span><input type="search" value={query} onChange={(event) => { setQuery(event.currentTarget.value); setLimit(40); }} placeholder="Search detected words" /></label>
          <label className="mock-field"><span>Page</span><select value={page} onChange={(event) => { setPage(event.currentTarget.value); setLimit(40); }}>
            <option value="all">All pages</option>{Array.from(new Set(regions.map((region) => region.page))).map((number) => <option key={number} value={number}>Page {number}</option>)}
          </select></label>
        </div>
        <p role="status">{filtered.length} {filtered.length === 1 ? "region" : "regions"} found</p>
        <div className="statement-field-groups">{filtered.slice(0, limit).map((region) => <TextRegionEditor key={region.id} region={region} edit={edits[region.id] ?? {}}
          onEdit={(edit) => updateRegion(region, edit)} onLocate={() => locate(region)} />)}</div>
        {filtered.length > limit && <button type="button" className="secondary-button scan-text-more" onClick={() => setLimit((count) => count + 40)}>Show more text</button>}
      </article>}
    </LivePreviewLayout>
  </section>;
}
