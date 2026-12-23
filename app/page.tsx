"use client";

import { useCallback, useEffect, useEffectEvent, useMemo, useRef, useState } from "react";
import { extractDocument, type DocumentExtraction } from "./lib/document-text";
import type { UpdatedDocument } from "./lib/document-export";
import { findFigures, readFigureTarget, rebalanceFigureChanges, type FigureCalculation, type FigureChange, type FigureStrategy } from "./lib/figure-engine";
import { LedgerWorkspace, type LedgerSource } from "./ledger-workspace";
import { ContinueWithPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument } from "./live-document-preview";
import { carryPreparedDocument, documentKind, newDocumentSession, workingPreview, type DocumentSession, type ReportWorkingPreview, type SessionPreview, type WorkingPreview } from "./lib/document-session";
import { PdfWordWorkspace } from "./pdf-word-workspace";
import { MockTransactionsWorkspace } from "./mock-transactions-workspace";
import { BatchSamplesWorkspace } from "./batch-samples-workspace";
import { ScanWorkspace } from "./scan-workspace";
import { ScannedTextWorkspace } from "./scanned-text-workspace";

import { findDates, interpretInstruction, shiftDateLabel, type DateMatch, type Direction } from "./lib/date-shifts";
export { findDates, interpretInstruction, shiftDateLabel } from "./lib/date-shifts";

export const dynamic = "force-static";

type TaskMode = "dates" | "figures" | "both" | "ledger" | "convert" | "mock" | "statement" | "scan" | "scan-text" | "batch-samples";
type View = "upload" | "processing" | "review" | "complete";
function isFigureChange(change: DateMatch | FigureChange): change is FigureChange {
  return "amountMinor" in change && typeof change.amountMinor === "bigint";
}

async function writePreview(file: File | null, extraction: DocumentExtraction, updates: Array<DateMatch | FigureChange>, task: TaskMode, signal: AbortSignal): Promise<UpdatedDocument> {
  signal.throwIfAborted();
  const selected = updates.filter((entry) => entry.selected);
  if (file && !selected.length) return { blob: file, fileName: file.name, updatedCount: 0 };
  const { createUpdatedDocument } = await import("./lib/document-export");
  signal.throwIfAborted();
  const changes = selected.map((entry) => ({ ...entry, kind: isFigureChange(entry) ? "figure" as const : "date" as const }));
  const exactFigures = selected.some(isFigureChange);
  const result = await createUpdatedDocument(file, extraction, changes, exactFigures);
  if ((exactFigures || task === "both") && result.updatedCount !== selected.length) {
    throw new Error("Some selected values could not be written. Review the selection before downloading.");
  }
  return result;
}

const demoText = `SERVICE AGREEMENT 2026
This Service Agreement becomes effective on March 12, 2026 and remains active through 31 December 2026.
The first reporting deadline is 30 April 2026. A quarterly review is scheduled for 06/15/2026.
All renewal requests must be received by 2026-08-01. The final evaluation will take place on November 30, 2026.
The agreement was signed on March 5, 2026.
Cash allocation: GHS 12,500.00
Operating reserve: GHS 7,500.00`;

function describeDateResult(result: ReturnType<typeof findDates>) {
  const count = result.dates.filter((date) => date.selected).length;
  const detected = count ? `I found ${count} date${count === 1 ? "" : "s"} ready to update.` : "No dates were selected automatically.";
  const review = result.needsReview ? ` Review ${result.needsReview} proposed date correction${result.needsReview === 1 ? "" : "s"} before export.` : "";
  const skipped = result.skipped ? ` ${result.skipped} date${result.skipped === 1 ? " was" : "s were"} excluded by your instruction.` : "";
  return detected + review + skipped;
}

export default function Home() {
  const inputRef = useRef<HTMLInputElement>(null);
  const [task, setTask] = useState<TaskMode>("dates");
  const [session, setSession] = useState<DocumentSession | null>(null);
  const [demo, setDemo] = useState(false);
  const [fileRevision, setFileRevision] = useState(0);
  const [sampleBatch, setSampleBatch] = useState(1);
  const [sessionNotice, setSessionNotice] = useState("");
  const [pendingTask, setPendingTask] = useState<TaskMode | null>(null);
  const [reportedPreview, setReportedPreview] = useState<{ owner: string; state: WorkingPreview } | null>(null);
  const file = session?.working ?? null;
  const fileName = file?.name ?? (demo ? "Service_Agreement_2026.docx" : "");
  const [extraction, setExtraction] = useState<DocumentExtraction | null>(null);
  const [draftEdited, setDraftEdited] = useState(false);
  const [months, setMonths] = useState(3);
  const [direction, setDirection] = useState<Direction>("forward");
  const [targetTotal, setTargetTotal] = useState("");
  const [figureStrategy, setFigureStrategy] = useState<FigureStrategy>("proportional");
  const [figureCalculation, setFigureCalculation] = useState<FigureCalculation | null>(null);
  const [ledgerSource, setLedgerSource] = useState<LedgerSource | null>(null);
  const [instruction, setInstruction] = useState("");
  const [refinement, setRefinement] = useState("");
  const [view, setView] = useState<View>("upload");
  const [progress, setProgress] = useState(0);
  const [dates, setDates] = useState<Array<DateMatch | FigureChange>>([]);
  const [notice, setNotice] = useState("");
  const [assistantMessage, setAssistantMessage] = useState("");
  const [interpretedInstruction, setInterpretedInstruction] = useState("");
  const [refining, setRefining] = useState(false);
  const [downloadedDocument, setDownloadedDocument] = useState<UpdatedDocument | null>(null);
  const [exportedFileName, setExportedFileName] = useState("");
  const [downloadedCount, setDownloadedCount] = useState(0);
  const extractionCache = useRef<{ file: File; task: Promise<DocumentExtraction> } | null>(null);
  const analysisRequest = useRef(0);

  const includesDates = task === "dates" || task === "both";
  const includesFigures = task === "figures" || task === "both";
  const isCombinedLedger = task === "both" && ledgerSource !== null;
  const previewOwner = `${task}:${fileRevision}:${isCombinedLedger}`;
  const reportWorkingPreview = useCallback<ReportWorkingPreview>((state) => {
    setReportedPreview({ owner: previewOwner, state });
  }, [previewOwner]);
  const resultType = task === "both" ? "updates" : task === "dates" ? "dates" : "figures";
  const signedMonths = months * (direction === "forward" ? 1 : -1);
  const selectedCount = dates.filter((date) => date.selected).length;
  const selectedFigureCount = dates.filter((change) => change.selected && isFigureChange(change)).length;
  const exampleDate = useMemo(() => shiftDateLabel("12 March 2026", signedMonths), [signedMonths]);
  const fallbackInstruction = `Move every calendar date ${direction} by ${months} month${months === 1 ? "" : "s"}. Preserve the original date format.`;
  const figureFallbackInstruction = targetTotal.trim()
    ? `Make all detected financial figures total ${targetTotal.trim()} ${figureStrategy === "proportional" ? "proportionally" : figureStrategy === "equal" ? "by sharing the difference equally" : "by changing only the final figure"}.`
    : "";
  const effectiveInstruction = instruction.trim() || [includesDates ? fallbackInstruction : "", includesFigures ? figureFallbackInstruction : ""].filter(Boolean).join(" ");
  const canAnalyze = Boolean(fileName && effectiveInstruction && (task !== "both" || readFigureTarget(instruction, targetTotal)));

  const loadExtraction = useCallback(() => {
    if (extraction) return Promise.resolve(extraction);
    if (!file) return Promise.resolve<DocumentExtraction>({ kind: "docx", text: demoText, pdfSpans: [] });
    if (extractionCache.current?.file === file) return extractionCache.current.task;
    const task = extractDocument(file).catch((error: unknown) => {
      if (extractionCache.current?.task === task) extractionCache.current = null;
      throw error;
    });
    extractionCache.current = { file, task };
    return task;
  }, [extraction, file]);

  const prepareReview = useCallback(async (signal: AbortSignal) => {
    const document = await loadExtraction();
    return writePreview(file, document, dates, task, signal);
  }, [loadExtraction, file, dates, task]);
  const prepareDraft = useCallback(async (signal: AbortSignal) => {
    const source = await loadExtraction();
    signal.throwIfAborted();
    const plan = includesDates ? interpretInstruction(effectiveInstruction, months, direction) : null;
    const dateResult = plan ? findDates(source.text, plan) : null;
    if (includesFigures && file) {
      const { hasTransactionColumns } = await import("./lib/ledger-docx");
      if (hasTransactionColumns(source.text)) {
        if (source.kind !== "docx") throw new Error("Use Edit statement to update the balances in this PDF.");
        // Show the original until Review opens the Transactions workspace.
        return { blob: file, fileName: file.name, updatedCount: 0 };
      }
    }
    const figureResult = includesFigures ? findFigures(source.text, effectiveInstruction, targetTotal, figureStrategy, dateResult?.dates) : null;
    return writePreview(file, source, [...(dateResult?.dates ?? []), ...(figureResult?.changes ?? [])], task, signal);
  }, [loadExtraction, file, includesDates, includesFigures, effectiveInstruction, months, direction, targetTotal, figureStrategy, task]);
  const review = useLiveDocument(view === "review" && selectedCount && !refining ? prepareReview : null, file ?? fileName);
  const showDraft = !session || session.working === session.original || draftEdited;
  const draft = useLiveDocument(view === "upload" && showDraft && canAnalyze && !isCombinedLedger && (includesDates || includesFigures) ? prepareDraft : null, file ?? fileName, 550);
  const original = file && { blob: file, fileName: file.name };
  const preparedDocument = view === "complete" ? downloadedDocument : review.current;
  const preparingPreview = review.pending || refining;
  const exportError = review.error || review.current?.warning || "";
  const activePreview = view === "review"
    ? workingPreview(selectedCount > 0 || refining, refining ? null : review.current, refining ? "" : review.error, Boolean(file))
    : view === "complete"
      ? workingPreview(Boolean(downloadedDocument), downloadedDocument, "", Boolean(file))
      : reportedPreview?.owner === previewOwner && view === "upload"
        ? reportedPreview.state : workingPreview(false, null);
  const activePreviewStatus = activePreview.status;

  const finishQueuedSwitch = useEffectEvent(() => {
    if (pendingTask && (activePreview.status === "ready" || activePreview.status === "idle")) {
      finishTaskSwitch(pendingTask, activePreview);
    }
  });
  useEffect(() => {
    if (!pendingTask || (activePreviewStatus !== "ready" && activePreviewStatus !== "idle")) return;
    const timer = window.setTimeout(finishQueuedSwitch, 0);
    return () => window.clearTimeout(timer);
  }, [pendingTask, activePreviewStatus]);

  function acceptFile(nextFile: File) {
    if (!documentKind(nextFile.name)) {
      setNotice("Please choose a Word .docx or PDF document. Save older .doc files as .docx first.");
      return;
    }
    if (nextFile.size > 25 * 1024 * 1024) {
      setNotice("This file is larger than 25 MB. Please choose a smaller document.");
      return;
    }
    updateWorkingDocument(newDocumentSession(nextFile), "");
  }

  function updateWorkingDocument(next: DocumentSession | null, message: string) {
    setPendingTask(null);
    setDraftEdited(false);
    setReportedPreview(null);
    analysisRequest.current++;
    setRefining(false);
    extractionCache.current = null;
    setFileRevision((revision) => revision + 1);
    advanceSampleBatch();
    setSession(next);
    setSessionNotice(message);
    setDemo(false);
    setView("upload");
    setExtraction(null);
    setNotice("");
    setDates([]);
    setFigureCalculation(null);
    setLedgerSource(null);
    setDownloadedDocument(null);
  }

  function advanceSampleBatch() {
    setSampleBatch((batch) => batch + 1);
  }

  function continueWithDocument(output: SessionPreview, fromActiveFile = true) {
    updateWorkingDocument(carryPreparedDocument(fromActiveFile ? session : null, output), "Working version saved. Choose a tool to continue without uploading again.");
    window.scrollTo({ top: 0, behavior: "instant" });
  }

  function useDemo() {
    setDemo(true);
    setExtraction({ kind: "docx", text: demoText, pdfSpans: [] });
    setNotice("");
    setDates([]);
    setFigureCalculation(null);
    if (includesFigures && !targetTotal.trim()) setTargetTotal("GHS 30,000.00");
  }

  function addPrompt(prompt: string) {
    setDraftEdited(true);
    setInstruction((current) => current.trim() ? `${current.trim()} ${prompt}` : prompt);
  }

  async function requestAnalysis(nextInstruction: string, showProcessing: boolean) {
    if (!fileName) return;
    const request = ++analysisRequest.current;
    if (showProcessing) {
      setView("processing");
      setProgress(12);
    } else {
      setRefining(true);
    }
    setNotice("");
    const interval = showProcessing
      ? window.setInterval(() => setProgress((current) => Math.min(86, current + (current < 50 ? 10 : 4))), 240)
      : undefined;

    try {
      const currentExtraction = await loadExtraction();
      if (request !== analysisRequest.current) return;
      setExtraction(currentExtraction);
      const text = currentExtraction.text;
      if (!text.trim()) {
        throw new Error("No readable text was found. If this is a scanned PDF, use a text-searchable PDF or export it with OCR first.");
      }

      const plan = includesDates ? interpretInstruction(nextInstruction, months, direction) : null;
      const dateResult = plan ? findDates(text, plan) : null;
      if (includesFigures) {
        if (file) {
          const { hasTransactionColumns, readLedger } = await import("./lib/ledger-docx");
          if (request !== analysisRequest.current) return;
          if (hasTransactionColumns(text)) {
            if (currentExtraction.kind !== "docx") throw new Error("This PDF has transaction balance columns. Open Edit statement to work on it directly.");
            const ledger = await readLedger(file);
            if (request !== analysisRequest.current) return;
            const target = readFigureTarget(nextInstruction, targetTotal)?.label;
            setLedgerSource({ name: file.name, file, ledger, target, dateReview: dateResult && plan ? { changes: dateResult.dates, summary: plan.summary } : undefined });
            if (task === "figures") setTask("ledger");
            setView("upload");
            return;
          }
        }
      }
      const figureResult = includesFigures ? findFigures(text, nextInstruction, targetTotal, figureStrategy, dateResult?.dates) : null;
      const updates = [...(dateResult?.dates ?? []), ...(figureResult?.changes ?? [])]
        .sort((a, b) => a.sourceIndex - b.sourceIndex)
        .map((change, index) => ({ ...change, id: index + 1 }));
      setDates(updates);
      setFigureCalculation(figureResult?.calculation ?? null);
      const dateMessage = dateResult ? describeDateResult(dateResult) : "";
      setAssistantMessage([dateMessage, figureResult?.assistantMessage].filter(Boolean).join(" "));
      setInterpretedInstruction([plan?.summary, figureResult?.summary].filter(Boolean).join(" "));
      if (figureResult?.calculation) {
        setTargetTotal(figureResult.calculation.targetDisplay);
        setFigureStrategy(figureResult.calculation.strategy);
        if (task === "figures") setInstruction("");
      }
      if (plan) {
        setMonths(plan.months);
        setDirection(plan.direction);
        if (instruction.trim() || !showProcessing) setInstruction(nextInstruction);
      }
      setProgress(100);
      setView("review");
    } catch (error) {
      if (request !== analysisRequest.current) return;
      setNotice(error instanceof Error ? error.message : "The document could not be read.");
      setView("upload");
    } finally {
      if (interval) window.clearInterval(interval);
      if (request === analysisRequest.current) setRefining(false);
    }
  }

  function analyze() {
    void requestAnalysis(effectiveInstruction, true);
  }

  function updateDate(id: number, value: string) {
    setDates((current) => current.map((date) => date.id === id ? { ...date, updated: value } : date));
  }

  function rebalanceSelection(next: Array<DateMatch | FigureChange>) {
    if (!figureCalculation) return next;
    const figures = rebalanceFigureChanges(next.filter(isFigureChange), figureCalculation);
    const byId = new Map(figures.map((change) => [change.id, change]));
    return next.map((change) => byId.get(change.id) ?? change);
  }

  function updateSelection(id: number, selected: boolean) {
    setDates((current) => rebalanceSelection(current.map((item) => item.id === id ? { ...item, selected } : item)));
  }

  function toggleAllSelections() {
    setDates((current) => {
      const selected = selectedCount !== current.length;
      return rebalanceSelection(current.map((item) => ({ ...item, selected })));
    });
  }

  function switchTask(nextTask: TaskMode) {
    if (nextTask === task) { setPendingTask(null); return; }
    if (activePreview.status === "pending" || activePreview.status === "error") {
      setPendingTask(nextTask);
      return;
    }
    finishTaskSwitch(nextTask, activePreview);
  }

  function finishTaskSwitch(nextTask: TaskMode, handoff: WorkingPreview) {
    setPendingTask(null);
    setDraftEdited(false);
    if (handoff.status === "ready") {
      updateWorkingDocument(carryPreparedDocument(handoff.fromActiveFile ? session : null, handoff.preview),
        "Your latest changes are saved in the shared working document.");
    } else if (nextTask === "mock" || nextTask === "statement") {
      advanceSampleBatch();
    }
    analysisRequest.current++;
    setRefining(false);
    setTask(nextTask);
    setView("upload");
    setInstruction("");
    setRefinement("");
    setDates([]);
    setFigureCalculation(null);
    setLedgerSource(null);
    setNotice("");
    setAssistantMessage("");
    setInterpretedInstruction("");
    setDownloadedDocument(null);
  }

  function downloadPreparedDocument(completeAfterDownload = true) {
    if (!preparedDocument) return;
    const anchor = document.createElement("a");
    const downloadUrl = URL.createObjectURL(preparedDocument.blob);
    anchor.href = downloadUrl;
    anchor.download = preparedDocument.fileName;
    anchor.style.display = "none";
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 60_000);
    setExportedFileName(preparedDocument.fileName);
    setDownloadedCount(preparedDocument.updatedCount);
    setDownloadedDocument(preparedDocument);
    if (completeAfterDownload) setView("complete");
  }

  function restart() {
    setView("upload");
    updateWorkingDocument(null, "");
    setExtraction(null);
    setDates([]);
    setProgress(0);
    setNotice("");
    setAssistantMessage("");
    setInterpretedInstruction("");
    setRefinement("");
    setDownloadedDocument(null);
    setExportedFileName("");
    setDownloadedCount(0);
    setFigureCalculation(null);
    setLedgerSource(null);
  }

  function chooseTask() {
    return <> <div className="task-switcher" role="group" aria-label="DateShift tools">
      <button aria-pressed={task === "dates"} className={task === "dates" ? "active" : ""} onClick={() => switchTask("dates")}><span aria-hidden="true">◷</span><b>Update dates</b><small>Shift calendar dates</small></button>
      <button aria-pressed={task === "figures"} className={task === "figures" ? "active" : ""} onClick={() => switchTask("figures")}><span aria-hidden="true">Σ</span><b>Balance figures</b><small>Reach an exact total</small></button>
      <button aria-pressed={task === "both"} className={task === "both" ? "active" : ""} onClick={() => switchTask("both")}><span aria-hidden="true">+</span><b>Dates &amp; figures</b><small>One updated file</small></button>
      <button aria-pressed={task === "ledger"} className={task === "ledger" ? "active" : ""} onClick={() => switchTask("ledger")}><span aria-hidden="true">±</span><b>Transactions</b><small>Calculate running balances</small></button>
      <button aria-pressed={task === "convert"} className={task === "convert" ? "active" : ""} onClick={() => switchTask("convert")}><span aria-hidden="true">W</span><b>PDF to Word</b><small>Convert to DOCX</small></button>
      <button aria-pressed={task === "mock"} className={task === "mock" ? "active" : ""} onClick={() => switchTask("mock")}><span aria-hidden="true">≡</span><b>Mock transactions</b><small>Generate test data</small></button>
      <button aria-pressed={task === "statement"} className={task === "statement" ? "active" : ""} onClick={() => switchTask("statement")}><span aria-hidden="true">▤</span><b>Edit statement</b><small>Review account fields</small></button>
      <button aria-pressed={task === "scan"} className={task === "scan" ? "active" : ""} onClick={() => switchTask("scan")}><span aria-hidden="true">▧</span><b>Scan document</b><small>Save as image-only PDF</small></button>
      <button aria-pressed={task === "scan-text"} className={task === "scan-text" ? "active" : ""} onClick={() => switchTask("scan-text")}><span aria-hidden="true">T</span><b>Edit scanned text</b><small>OCR and font matching</small></button>
      <button aria-pressed={task === "batch-samples"} className={task === "batch-samples" ? "active" : ""} onClick={() => switchTask("batch-samples")}><span aria-hidden="true">▥</span><b>Batch samples</b><small>Generate a test set</small></button>
    </div>
    {pendingTask && <div className="notice" role={activePreview.status === "error" ? "alert" : "status"}>
      {activePreview.status === "error"
        ? <>Your latest changes need attention before switching tools. {activePreview.message} <button className="secondary-button" type="button" onClick={() => finishTaskSwitch(pendingTask, { status: "idle" })}>Switch with saved version</button></>
        : <>Saving your latest changes before opening the next tool…</>}
      {" "}<button className="secondary-button" type="button" onClick={() => setPendingTask(null)}>Stay here</button>
    </div>}
    </>;
  }

  const kind = file && documentKind(file.name);
  const uploadProps = { initialFile: file, onFile: acceptFile, onContinue: continueWithDocument, onWorkingPreview: reportWorkingPreview };
  const sharedDocument = session && <div className="shared-document" aria-label="Shared working document">
    <div><strong>{session.working === session.original ? "Shared document" : "Working version"}</strong><span title={fileName}>{fileName}</span>
      <small>Your applied changes follow you automatically when switching tools in this tab. Review the latest preview before exporting.</small>
      {sessionNotice && <p role="status">{sessionNotice}</p>}</div>
    {session.working !== session.original && <button className="secondary-button" type="button"
      onClick={() => updateWorkingDocument(newDocumentSession(session.original), "Original restored.")}>Restore original</button>}
    {kind === "pdf" && (task === "mock" || task === "ledger") && <div className="shared-document-options">
      <small>This tool needs a Word file. Convert the shared PDF without re-uploading, or open it in Edit statement.</small>
      <button className="secondary-button" type="button" onClick={() => switchTask("convert")}>Convert shared PDF to Word</button>
      <button className="secondary-button" type="button" onClick={() => switchTask("statement")}>Open shared PDF in Edit statement</button>
    </div>}
    {kind === "docx" && task === "convert" && <p>This shared file is already Word. Switch to an editing tool to continue.</p>}
  </div>;

  return (
    <main className="app-shell">
      <header className="topbar">
        <a className="brand" href="#workspace" aria-label="DateShift home"><span className="brand-mark" aria-hidden="true"><i /></span><span>DateShift <em>AI</em></span></a>
        <nav aria-label="Primary navigation"><a className="active" href="#workspace">Workspace</a><a href="#how-it-works">How it works</a><a href="#privacy">Privacy</a></nav>
        <div className="header-actions"><span className="engine-status"><i /> Private mode ready</span><button className="avatar" aria-label="Open account menu">AM</button></div>
      </header>

      {view === "upload" && (
        <>
          <section className="hero" id="workspace">
            <div>
              <span className="eyebrow">PRIVATE DOCUMENT EDITOR</span>
              <h1>{task === "batch-samples" ? "Generate a batch of test statements" : task === "scan-text" ? "Edit text inside scanned files" : task === "scan" ? "Save as a scanned PDF" : task === "statement" ? "Edit an uploaded statement" : task === "mock" ? "Mock transaction generator" : task === "convert" ? "Convert PDF to Word" : task === "both" ? "Update dates and figures" : task === "ledger" ? "Transaction balances" : task === "dates" ? <>Move every date.<br /><span>Keep the document.</span></> : <>Balance every figure.<br /><span>Reach the exact total.</span></>}</h1>
              <p>{task === "batch-samples" ? "Create clearly marked synthetic test statements with unique sample profile details, distinct reconciled balances, and Word or PDF export." : task === "scan-text" ? "Recognize printed words in Word and PDF documents using OCR. Edit text in its original position with a matching font style and review the PDF before downloading." : task === "scan" ? "Turn each page of a Word or PDF file into an image. Preview the scanned PDF before downloading it. Text selection and search require OCR." : task === "statement" ? "Review account fields, adjust dates and transaction balances, and export a SAMPLE copy of a Word or PDF statement." : task === "mock" ? "Build a sample statement with exact payroll, transaction balances, and a reusable account profile. Preview it before exporting to Word or PDF." : task === "convert" ? "Create a Word document from a PDF, then preview it before downloading." : task === "both" ? "Shift dates and recalculate financial figures in a single Word or text-based PDF document." : task === "ledger" ? "Reconcile a Word transaction table, then model how an opening balance, debits, and credits reach your target closing balance." : task === "dates" ? "Upload a Word or PDF document. DateShift updates approved dates inside a new copy while retaining the original document’s remaining content and layout." : "Find financial figures, calculate an exact target total without rounding drift, and write the approved amounts into a new Word or PDF copy."}</p>
              {chooseTask()}
            </div>
            <div className="trust-card" id="privacy"><span className="shield" aria-hidden="true">✓</span><div><strong>Private on-device mode</strong><small>Your document stays in this browser and is never uploaded to our server.</small></div></div>
          </section>

          {task !== "batch-samples" && sharedDocument}
          {task === "batch-samples" ? <BatchSamplesWorkspace /> : task === "mock" || task === "statement" ? <MockTransactionsWorkspace key={`${task}-${fileRevision}`} uploadedMode={task === "statement"}
            batch={sampleBatch} onRegenerate={advanceSampleBatch} preserveInput={Boolean(session && session.working !== session.original)} {...uploadProps} />
            : task === "convert" ? <PdfWordWorkspace key={fileRevision} {...uploadProps} />
            : task === "scan" ? <ScanWorkspace key={fileRevision} {...uploadProps} />
            : task === "scan-text" ? <ScannedTextWorkspace key={fileRevision} originalFile={session?.original ?? file} {...uploadProps} />
            : task === "ledger" || isCombinedLedger ? <LedgerWorkspace key={`${task}-${fileRevision}`} {...uploadProps}
              initialSource={ledgerSource} onBackToSettings={isCombinedLedger ? () => setLedgerSource(null) : undefined} /> : <>
          <LivePreviewLayout className="live-home-layout" preview={<LiveDocumentPreview
            file={draft.file?.blob !== file ? draft.file : null} original={original}
            pending={draft.pending} error={draft.error} retry={draft.error ? draft.retry : undefined}
            note={!showDraft ? "Showing your latest working document. Review additional edits when you are ready." : draft.current?.warning ?? (draft.current?.blob === file ? "Showing the source. Review your settings to confirm and apply available changes." : "The draft follows your settings. Review the proposed changes before downloading.")} />}>
          <section className="workspace-grid">
            <article className="panel upload-panel">
              <div className="panel-heading"><span className="step">01</span><div><h2>Add your document</h2><p>DOCX or text-based PDF, up to 25 MB</p></div></div>
              <button className={`dropzone ${fileName ? "has-file" : ""}`} onClick={() => inputRef.current?.click()} onDragOver={(event) => event.preventDefault()} onDrop={(event) => { event.preventDefault(); const dropped = event.dataTransfer.files[0]; if (dropped) acceptFile(dropped); }}>
                <input ref={inputRef} type="file" accept=".docx,.pdf" onChange={(event) => { const chosen = event.target.files?.[0]; if (chosen) acceptFile(chosen); }} />
                <span className="file-icon" aria-hidden="true"><i>{fileName ? "✓" : "+"}</i></span>
                {fileName ? <><strong>{fileName}</strong><small>{file ? `${Math.max(.1, file.size / 1024 / 1024).toFixed(1)} MB · Ready for private analysis` : "Sample document · Ready for analysis"}</small><span className="replace-file">Choose a different file</span></> : <><strong>Drop your document here</strong><small>or <u>browse your files</u></small><span className="format-pills"><i>DOCX</i><i>PDF</i></span></>}
              </button>
              {notice && <p className="notice" role="alert">{notice}</p>}
              {!fileName && <button className="demo-button" onClick={useDemo}><span>✦</span> Try with a sample document</button>}

              {includesDates && (
                <div className="compact-duration">
                  <div className="direction-tabs" aria-label="Default date shift direction"><button className={direction === "forward" ? "active" : ""} onClick={() => { setDraftEdited(true); setDirection("forward"); }}>Move forward</button><button className={direction === "backward" ? "active" : ""} onClick={() => { setDraftEdited(true); setDirection("backward"); }}>Move backward</button></div>
                  <div className="month-stepper"><button onClick={() => { setDraftEdited(true); setMonths(Math.max(1, months - 1)); }} aria-label="Decrease months">−</button><div><strong>{months}</strong><span>month{months === 1 ? "" : "s"} {direction}</span></div><button onClick={() => { setDraftEdited(true); setMonths(Math.min(24, months + 1)); }} aria-label="Increase months">+</button></div>
                  <div className="example-shift"><span>DEFAULT EXAMPLE</span><p><s>12 March 2026</s><b>→</b><strong>{exampleDate}</strong></p></div>
                </div>
              )}
              {includesFigures && (
                <div className="figure-controls">
                  <label><span>{task === "both" ? "Target total or ledger closing balance" : "Target total"}</span><input value={targetTotal} onChange={(event) => { setDraftEdited(true); setTargetTotal(event.target.value); }} placeholder="GHS 50,000.00" inputMode="decimal" /></label>
                  <label><span>Adjustment method</span><select value={figureStrategy} onChange={(event) => { setDraftEdited(true); setFigureStrategy(event.target.value as FigureStrategy); }}><option value="proportional">Adjust proportionally</option><option value="equal">Share difference equally</option><option value="last">Change final figure only</option></select></label>
                  <div className="calculation-note"><span>✓</span><p><strong>Exact-total calculation</strong><small>Uses integer minor units so rounding cannot change the requested total.</small></p></div>
                </div>
              )}
            </article>

            <article className="panel chat-panel">
              <div className="panel-heading"><span className="step orange">02</span><div><h2>Tell DateShift what to change</h2><p>Common instructions work in your own words</p></div></div>
              <div className="chat-message assistant-message"><span className="ai-avatar">DS</span><p>{task === "both" ? "Set the date shift and target amount, or include both in your instruction. If your Word file has a transaction table, the target becomes its closing balance." : task === "dates" ? "I recognize common numeric, written-month, weekday, timestamp, and mixed-separator date styles—including 01-Dec-2025. I also understand forward or backward month shifts, exclusions, and month-end preservation." : "Tell me the exact total you need. I can detect currency amounts and financial figures, exclude dates and likely IDs, then adjust the selected values proportionally, equally, or by changing only the final figure."}</p></div>
              {task === "figures" && <button className="ledger-mode-link" onClick={() => switchTask("ledger")}>Working with debits, credits, and running balances? Open Transactions.</button>}
              <label className="instruction-compose" htmlFor="instruction">
                <span>Your instruction</span>
                <textarea id="instruction" maxLength={600} value={instruction} onChange={(event) => { setDraftEdited(true); setInstruction(event.target.value); }} placeholder={task === "both" ? "Move dates forward 3 months and make the cash figures total GHS 50,000.00." : task === "dates" ? fallbackInstruction : "Make all cash figures total GHS 50,000.00 proportionally."} rows={5} />
                <small>{instruction.length}/600</small>
              </label>
              <div className="quick-prompts" aria-label="Suggested instructions">
                {includesDates && <><button onClick={() => addPrompt(`Move all dates ${direction} ${months} months.`)}>All dates</button><button onClick={() => addPrompt("Leave signature dates unchanged.")}>Skip signatures</button><button onClick={() => addPrompt("Keep month-end dates at the end of the new month.")}>Preserve month-end</button></>}
                {includesFigures && <><button onClick={() => addPrompt("Adjust all cash figures proportionally.")}>Proportional</button><button onClick={() => addPrompt("Share the difference equally.")}>Equal difference</button><button onClick={() => addPrompt("Change only the final figure.")}>Final figure only</button></>}
              </div>
              <button className="primary-button" disabled={!canAnalyze} onClick={analyze}>{task === "both" ? "Review dates and figures" : task === "dates" ? "Find & update dates" : "Calculate exact figures"}</button>
            </article>
          </section>
          </LivePreviewLayout>

          <section className="preview-strip" id="how-it-works">
            <div className="preview-heading"><span className="spark">✦</span><div><strong>Download an updated document</strong><small>Preview date and figure changes in the same DOCX or text-based PDF you’ll download.</small></div></div>
            <div className="process-steps"><span><i>1</i> Upload</span><b>→</b><span><i>2</i> Instruct</span><b>→</b><span><i>3</i> Review</span></div>
          </section>
          </>}
        </>
      )}

      {view === "processing" && (
        <section className="focus-view processing-view" aria-live="polite">
          <div className="processing-orbit"><span className="document-glyph">DS</span><i /><i /><i /></div>
          <span className="eyebrow">READING YOUR DOCUMENT</span>
          <h2>{task === "both" ? "Finding dates and calculating figures" : task === "dates" ? "Finding dates in context" : "Calculating exact figures"}</h2>
          <p>{task === "both" ? "DateShift is preparing the date shift and checking which financial amounts can be recalculated." : task === "dates" ? "DateShift is extracting the document text locally, interpreting your instruction, and preparing an editable result." : "DateShift is identifying financial figures, excluding date values, and balancing the selected amounts to your exact target."}</p>
          <div className="progress-track"><span style={{ width: `${progress}%` }} /></div>
          <div className="progress-meta"><span>{progress < 50 ? "Reading document content" : progress < 90 ? "Applying your instruction" : "Preparing your review"}</span><strong>{progress}%</strong></div>
          <div className="file-chip"><span>DS</span><div><strong>{fileName}</strong><small>Private browser processing</small></div></div>
        </section>
      )}

      {view === "review" && (
        <section className="review-view" id="workspace">
          {chooseTask()}
          {sharedDocument}
          <div className="review-topline"><button className="back-button" onClick={() => setView("upload")}>← Back</button><span className="eyebrow">{task === "both" ? "DATE & FIGURE RESULTS" : task === "dates" ? "DATE RESULT" : "FIGURE RESULT"}</span><span className="secure-badge">✓ Private browser processing</span></div>
          <div className="review-heading"><div><h1>Review your <span>{task === "both" ? "changes." : task === "dates" ? "date updates." : "calculated figures."}</span></h1><p>{dates.length ? `${selectedCount} of ${dates.length} proposed ${resultType} selected in ${fileName}.` : `No ${resultType} matched your instruction in ${fileName}.`}</p></div><div className="shift-summary"><small>{task === "dates" ? "DEFAULT ADJUSTMENT" : "FIGURE TOTAL"}</small><strong>{task === "dates" ? <>{direction === "forward" ? "+" : "−"}{months} <span>month{months === 1 ? "" : "s"}</span></> : <>{(selectedFigureCount ? figureCalculation?.targetDisplay : figureCalculation?.currentDisplay) ?? "—"}<span>{selectedFigureCount && figureCalculation ? `from ${figureCalculation.currentDisplay}` : "source total"}</span></>}</strong></div></div>

          <div className="ai-summary"><span className="ai-avatar">DS</span><div><strong>{assistantMessage || "Analysis complete."}</strong><p><b>I understood:</b> {interpretedInstruction || effectiveInstruction}</p></div></div>

          <LivePreviewLayout preview={<LiveDocumentPreview {...review} pending={preparingPreview} original={original}
            retry={review.error ? review.retry : undefined} empty="Select an update to preview the edited copy."
            note={review.current?.warning || "The preview and download use the same file."}
            actions={<><button type="button" className="primary-button" disabled={!preparedDocument} onClick={() => downloadPreparedDocument()}>
              Download updated {extraction?.kind === "pdf" ? "PDF" : "Word file"}
            </button><ContinueWithPreview file={preparedDocument} onContinue={continueWithDocument} /></>} />}>
          {dates.length ? (
              <div className="review-layout">
              <article className="review-list-card">
                <div className="review-list-header"><div><strong>{task === "both" ? "Date and figure updates" : task === "dates" ? "Detected date updates" : "Calculated figure updates"}</strong><span>{selectedCount} of {dates.length} selected</span></div><button onClick={toggleAllSelections}>{selectedCount === dates.length ? "Clear all" : "Select all"}</button></div>
                <div className="date-list">
                  {dates.map((date) => (
                    <div className={`date-row ${date.selected ? "selected" : ""}`} key={date.id}>
                      <label className="check-control" aria-label={`Include ${date.original}`}><input type="checkbox" checked={date.selected} onChange={(event) => updateSelection(date.id, event.target.checked)} /><span>✓</span></label>
                      <div className="date-detail"><div className="context-line"><span>{date.context}</span><b>{task === "both" ? isFigureChange(date) ? "Figure" : "Date" : `${date.confidence}% match`}</b></div><div className="date-change"><s>{date.original}</s><i>→</i><input maxLength={80} readOnly={isFigureChange(date)} aria-label={`Updated value for ${date.original}`} value={date.updated} onChange={(event) => updateDate(date.id, event.target.value)} /></div><small className="date-reason">{date.reason}</small></div>
                    </div>
                  ))}
                </div>
              </article>
              <aside className="export-card">
                <div className="refine-chat"><span className="ai-avatar">DS</span><div><strong>Refine the result</strong><small>Add another instruction</small></div></div>
                <textarea value={refinement} onChange={(event) => setRefinement(event.target.value)} placeholder={task === "both" ? "e.g. Keep the signing date unchanged and use GHS 75,000" : task === "dates" ? "e.g. Keep the signing date unchanged" : "e.g. Use GHS 75,000 and change only the final figure"} rows={3} />
                <button className="secondary-button refine-button" disabled={!refinement.trim() || refining} onClick={() => { const combined = `${effectiveInstruction} ${refinement.trim()}`; setRefinement(""); void requestAnalysis(combined, false); }}>{refining ? "Updating…" : "Apply instruction"}</button>
                <dl><div><dt>Document</dt><dd>{fileName}</dd></div>{includesDates && <div><dt>Dates selected</dt><dd>{selectedCount - selectedFigureCount}</dd></div>}{includesFigures && <div><dt>Figures selected</dt><dd>{selectedFigureCount}</dd></div>}{figureCalculation && selectedFigureCount > 0 && <div><dt>Calculated total</dt><dd>{figureCalculation.targetDisplay}</dd></div>}<div><dt>Output check</dt><dd>{preparedDocument ? "Verified" : preparingPreview ? "Preparing" : "Not ready"}</dd></div><div><dt>Processing</dt><dd>Private</dd></div></dl>
                {exportError && <p className="notice export-error" role="alert">{exportError}</p>}
                <button className="primary-button" disabled={!selectedCount || preparingPreview || !preparedDocument} onClick={() => downloadPreparedDocument()}>{preparingPreview ? "Preparing verified preview…" : `Download updated ${extraction?.kind === "pdf" ? "PDF" : "Word file"}`} <span>↓</span></button>
                <small className="export-note">The download button uses the same file as the live preview.</small>
              </aside>
              </div>
          ) : (
            <div className="empty-state"><span>⌕</span><h3>No matching {resultType}</h3><p>Change the instruction or choose another document.</p><div><button className="secondary-button" onClick={restart}>Choose another file</button><button className="primary-button" onClick={() => setView("upload")}>Change instruction</button></div></div>
          )}
          </LivePreviewLayout>
        </section>
      )}

      {view === "complete" && (
        <section className="focus-view complete-view">
          {chooseTask()}
          {sharedDocument}
          <div className="success-ring">✓</div><span className="eyebrow">UPDATED DOCUMENT DOWNLOADED</span><h2>Your updated document is ready.</h2><p><strong>{exportedFileName || fileName}</strong> contains {downloadedCount} approved update{downloadedCount === 1 ? "" : "s"}.</p>
          {exportError && <p className="notice" role="alert">{exportError}</p>}
          <div className="completion-summary"><div><small>DOCUMENT FORMAT</small><strong>{extraction?.kind === "pdf" ? "PDF" : "Word (.docx)"}</strong></div><div><small>UPDATES APPLIED</small><strong>{downloadedCount}</strong></div><div><small>FILE STATUS</small><strong className="green">Downloaded</strong></div></div>
          <div className="completion-actions"><button className="primary-button" disabled={!preparedDocument} onClick={() => downloadPreparedDocument(false)}>Download updated file again <span>↓</span></button><ContinueWithPreview file={preparedDocument} onContinue={continueWithDocument} /><button className="secondary-button new-document" onClick={restart}>Process another document <span>→</span></button></div>
        </section>
      )}
    </main>
  );
}
