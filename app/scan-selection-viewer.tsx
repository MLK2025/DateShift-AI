"use client";

import { useEffect, useMemo, useRef, useState, type PointerEvent } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { scanRegionBounds, scanSpanBounds, type ScannedTextRegion } from "./lib/scanned-text";
import type { PdfStatementChange } from "./lib/uploaded-statement-pdf";

type Selection = { region: ScannedTextRegion; first: number; last: number };
type Drag = Selection & { pointerId: number };
type RenderedPage = { file: File; page: number; width: number; height: number };

export function ScanSelectionViewer({ file, page, onPage, regions, selected, changes, onSelect }: {
  file: File; page: number; onPage: (number: number) => void; regions: ScannedTextRegion[];
  selected: ScannedTextRegion | null; changes: PdfStatementChange[];
  onSelect: (region: ScannedTextRegion, first: number, last: number) => void;
}) {
  const [opened, setOpened] = useState<{ file: File; pdf: PDFDocumentProxy } | null>(null);
  const [rendered, setRendered] = useState<RenderedPage | null>(null);
  const [error, setError] = useState("");
  const [zoom, setZoom] = useState(1);
  const [draft, setDraft] = useState<Selection | null>(null);
  const drag = useRef<Drag | null>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const stage = useRef<HTMLDivElement>(null);
  const pdf = opened?.file === file ? opened.pdf : null;
  const ready = rendered?.file === file && rendered.page === page ? rendered : null;

  useEffect(() => {
    let disposed = false;
    let task: Awaited<ReturnType<typeof import("./lib/document-text")["openPdf"]>> | undefined;
    void (async () => {
      try {
        const { openPdf } = await import("./lib/document-text");
        task = await openPdf(file);
        if (disposed) { await task.destroy(); return; }
        const document = await task.promise;
        if (!disposed) { setOpened({ file, pdf: document }); setError(""); }
      } catch (failure) {
        if (!disposed) setError(failure instanceof Error ? failure.message : "The source PDF could not be displayed.");
      }
    })();
    return () => { disposed = true; void task?.destroy(); };
  }, [file]);

  useEffect(() => {
    if (!pdf || !canvas.current) return;
    const controller = new AbortController();
    const { signal } = controller;
    const destination = canvas.current;
    void (async () => {
      try {
        const sourcePage = await pdf.getPage(page);
        const base = sourcePage.getViewport({ scale: 1 });
        const viewport = sourcePage.getViewport({ scale: Math.min(3, 2800 / Math.max(base.width, base.height)) });
        const { renderPdfCanvas } = await import("./lib/pdf-word-positioned");
        const artwork = await renderPdfCanvas(sourcePage, viewport, signal);
        try {
          signal.throwIfAborted();
          destination.width = artwork.canvas.width;
          destination.height = artwork.canvas.height;
          destination.getContext("2d")!.drawImage(artwork.canvas, 0, 0);
          setRendered({ file, page, width: base.width, height: base.height });
          setError("");
        } finally { artwork.canvas.width = artwork.canvas.height = 0; sourcePage.cleanup(); }
      } catch (failure) {
        if (!signal.aborted) setError(failure instanceof Error ? failure.message : "The source page could not be displayed.");
      }
    })();
    return () => { controller.abort(); };
  }, [file, pdf, page]);

  const pageRegions = useMemo(() => regions.filter((region) => region.page === page), [regions, page]);
  const highlighted = new Set(draft ? draft.region.spans.slice(Math.min(draft.first, draft.last), Math.max(draft.first, draft.last) + 1)
    : selected?.spans ?? []);

  function startDrag(event: PointerEvent<HTMLButtonElement>, region: ScannedTextRegion, index: number) {
    if (event.button !== 0 || event.shiftKey) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    drag.current = { pointerId: event.pointerId, region, first: index, last: index };
    setDraft({ ...drag.current });
  }

  function moveDrag(event: PointerEvent<HTMLButtonElement>) {
    const active = drag.current;
    const bounds = stage.current?.getBoundingClientRect();
    if (!active || active.pointerId !== event.pointerId || !bounds || !ready) return;
    const x = (event.clientX - bounds.left) * ready.width / bounds.width;
    const y = (event.clientY - bounds.top) * ready.height / bounds.height;
    const line = scanRegionBounds(active.region.spans, ready.height);
    const tolerance = Math.max(4, line.bottom - line.top);
    if (y < line.top - tolerance || y > line.bottom + tolerance) return;
    let closest = 0, distance = Infinity;
    for (const [index, span] of active.region.spans.entries()) {
      const box = scanSpanBounds(span, ready.height);
      const gap = Math.abs(x - (box.left + box.right) / 2);
      if (gap < distance) { closest = index; distance = gap; }
    }
    if (closest !== active.last) { active.last = closest; setDraft({ ...active }); }
  }

  function finishDrag(event: PointerEvent<HTMLButtonElement>, commit: boolean) {
    const active = drag.current;
    if (!active || active.pointerId !== event.pointerId) return;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
    drag.current = null;
    setDraft(null);
    if (commit) onSelect(active.region, active.first, active.last);
  }

  return <div className="scan-selection-viewer">
    <div className="scan-page-toolbar">
      <div className="scan-page-navigation">
        <button type="button" className="secondary-button" disabled={!pdf || page <= 1} onClick={() => onPage(page - 1)} aria-label="Previous source page">Previous</button>
        <label className="mock-field"><span className="scan-visually-hidden">Source page</span><select value={page} disabled={!pdf}
          onChange={(event) => onPage(Number(event.currentTarget.value))} aria-label="Source page">
          {Array.from({ length: pdf?.numPages ?? 1 }, (_, index) => <option key={index} value={index + 1}>Page {index + 1} of {pdf?.numPages ?? 1}</option>)}
        </select></label>
        <button type="button" className="secondary-button" disabled={!pdf || page >= pdf.numPages} onClick={() => onPage(page + 1)} aria-label="Next source page">Next</button>
      </div>
      <label className="mock-field"><span className="scan-visually-hidden">Source zoom</span><select aria-label="Source zoom" value={zoom} onChange={(event) => setZoom(Number(event.currentTarget.value))}>
        <option value={1}>Fit width</option><option value={1.5}>150%</option><option value={2}>200%</option><option value={3}>300%</option>
      </select></label>
    </div>
    {error && <p role="alert" className="notice">{error}</p>}
    {/* eslint-disable-next-line jsx-a11y/no-noninteractive-tabindex -- Make the scrollable source page keyboard-accessible. */}
    <div className="scan-selection-viewport" role="region" aria-label="Selectable source page" tabIndex={0}>
      {!ready && <p className="scan-selection-loading" role="status">Rendering source page…</p>}
      <div ref={stage} className="scan-selection-page" style={{ width: `${zoom * 100}%`, aspectRatio: ready ? `${ready.width} / ${ready.height}` : "" }} hidden={!ready}>
        <canvas ref={canvas} aria-label={`Original page ${page}`} />
        {ready && pageRegions.flatMap((region) => region.spans.map((span, index) => {
          const bounds = scanSpanBounds(span, ready.height);
          const active = highlighted.has(span);
          const approved = changes.some(({ start, original }) => start < span.end && start + original.length > span.start);
          return <button key={`${region.id}:${span.start}`} type="button" aria-label={`Select ${span.text} on page ${page}`} title={span.text} aria-pressed={active}
            className={`scan-word-target${active ? " selected" : ""}${approved ? " approved" : ""}`}
            style={{ left: `${bounds.left / ready.width * 100}%`, top: `${bounds.top / ready.height * 100}%`,
              width: `${(bounds.right - bounds.left) / ready.width * 100}%`, height: `${(bounds.bottom - bounds.top) / ready.height * 100}%` }}
            onPointerDown={(event) => startDrag(event, region, index)} onPointerMove={moveDrag}
            onPointerUp={(event) => finishDrag(event, true)} onPointerCancel={(event) => finishDrag(event, false)}
            onClick={(event) => {
              if (event.shiftKey) {
                const first = selected ? region.spans.indexOf(selected.spans[0]) : -1;
                onSelect(region, first < 0 ? index : first, index);
              } else if (event.detail === 0) onSelect(region, index, index);
            }} />;
        }))}
      </div>
    </div>
  </div>;
}
