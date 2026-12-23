"use client";

import { useCallback, useMemo, useState } from "react";
import { DownloadPreview, LiveDocumentPreview, LivePreviewLayout, useLiveDocument } from "./live-document-preview";
import { exportBatchSample, generateBatchSamples, maxBatchProfiles, type BatchSamples } from "./lib/batch-samples";
import { formatMoney } from "./lib/ledger";
import { statementSaveFormats, type StatementSaveFormat } from "./lib/statement-save-format";

export function BatchSamplesWorkspace() {
  const [labels, setLabels] = useState("");
  const [minimum, setMinimum] = useState("10000.00");
  const [maximum, setMaximum] = useState("");
  const [format, setFormat] = useState<StatementSaveFormat>("docx");
  const [batch, setBatch] = useState<BatchSamples | null>(null);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [error, setError] = useState("");
  const [exporting, setExporting] = useState(false);
  const [exportProgress, setExportProgress] = useState("");
  const selected = batch?.items[selectedIndex] ?? null;
  const previewScope = useMemo(() => ({ selected, format }), [selected, format]);
  const prepare = useCallback(async (signal: AbortSignal, progress: (message: string) => void) => {
    if (!selected) throw new Error("Generate a test batch first.");
    signal.throwIfAborted();
    return exportBatchSample(selected, format, (completed, total) => progress(`Scanning page ${completed} of ${total}…`), signal);
  }, [selected, format]);
  const live = useLiveDocument(selected ? prepare : null, previewScope);

  function generate() {
    setError("");
    setExportProgress("");
    try {
      const random = crypto.getRandomValues(new Uint32Array(3));
      const id = Array.from(random.slice(0, 2), (value) => value.toString(16).padStart(8, "0")).join("").toUpperCase();
      const next = generateBatchSamples({ labels, minimum, maximum, id, now: new Date(), seed: random[2] });
      setBatch(next);
      setSelectedIndex(0);
    } catch (failure) {
      setBatch(null);
      setError(failure instanceof Error ? failure.message : "The batch could not be generated.");
    }
  }

  async function downloadBatch() {
    if (!batch || exporting) return;
    setExporting(true);
    setError("");
    try {
      const { default: JSZip } = await import("jszip");
      const zip = new JSZip();
      for (const [index, item] of batch.items.entries()) {
        setExportProgress(`Preparing ${index + 1} of ${batch.items.length} test documents…`);
        const output = await exportBatchSample(item, format, (completed, total) => setExportProgress(`Preparing document ${index + 1} of ${batch.items.length} · page ${completed} of ${total}…`));
        zip.file(output.fileName, await output.blob.arrayBuffer());
      }
      setExportProgress("Packaging test documents…");
      const archive = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
      const url = URL.createObjectURL(archive);
      const link = document.createElement("a");
      link.href = url;
      link.download = `DateShift-TEST-${batch.id}-${format}-SAMPLE.zip`;
      link.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
      setExportProgress(`${batch.items.length} sample documents downloaded.`);
    } catch (failure) {
      setError(failure instanceof Error ? failure.message : "The batch could not be downloaded.");
      setExportProgress("");
    } finally {
      setExporting(false);
    }
  }

  return <section className="mock-workspace" aria-label="Batch sample generator">
    <LivePreviewLayout preview={<LiveDocumentPreview {...live} retry={live.error ? live.retry : undefined}
      empty="Generate a test batch and select a profile to preview its document."
      note={selected ? `Test profile: ${selected.label}. Each document contains a visible SAMPLE mark and fictional identifiers.` : "Standalone synthetic test data, generated in your browser."}
      actions={<DownloadPreview file={live.current} label="Download selected sample" />} />}>
      <article className="panel mock-table batch-sample-controls" id="how-it-works">
        <div className="mock-table-heading"><div><h2>Create test profiles</h2>
          <p>Generate independent, clearly labeled sample ledgers using a generic test layout. Each profile receives fictional account details and distinct reconciled amounts.</p></div></div>
        <label className="mock-field"><span>Test profile labels (one per line)</span>
          <textarea rows={6} value={labels} maxLength={maxBatchProfiles * 65} disabled={exporting}
            placeholder={"Example Profile A\nExample Profile B\nExample Profile C"} onChange={(event) => setLabels(event.currentTarget.value)} /></label>
        <div className="batch-balance-fields">
          <label className="mock-field"><span>Minimum closing balance (GHS)</span><input value={minimum} inputMode="decimal" disabled={exporting} onChange={(event) => setMinimum(event.currentTarget.value)} /></label>
          <label className="mock-field"><span>Maximum closing balance (optional)</span><input value={maximum} inputMode="decimal" disabled={exporting}
            placeholder="Automatic range" onChange={(event) => setMaximum(event.currentTarget.value)} /></label>
        </div>
        <p className="muted">Up to {maxBatchProfiles} sample profiles. Leave the maximum empty for an automatic balance range.</p>
        <button type="button" className="primary-button" onClick={generate} disabled={exporting}>Generate test batch</button>
      </article>
      {error && <p className="notice" role="alert">{error}</p>}
      {batch && <article className="panel mock-table">
        <div className="mock-table-heading"><div><h2>Batch results</h2>
          <p>{batch.items.length} test profiles · Closing balances GHS {formatMoney(batch.minimum)} to {formatMoney(batch.maximum)}</p></div></div>
        <div className="batch-export-controls">
          <label className="mock-field"><span>Save each document as</span><select value={format} disabled={exporting} onChange={(event) => setFormat(event.currentTarget.value as StatementSaveFormat)}>
            {Object.entries(statementSaveFormats).map(([value, info]) => <option key={value} value={value}>{info.option}</option>)}
          </select></label>
          <button type="button" className="primary-button" disabled={exporting} onClick={() => void downloadBatch()}>{exporting ? "Preparing ZIP…" : "Download all samples (.zip)"}</button>
        </div>
        {exportProgress && <p role="status">{exportProgress}</p>}
        <div className="ledger-table-scroll mock-table-scroll" role="region" aria-label="Generated test profiles">
          <table><thead><tr><th scope="col">Test profile</th><th scope="col">Opening</th><th scope="col">Debits</th><th scope="col">Credits</th><th scope="col">Closing</th>
            <th scope="col">Mock account ID</th><th scope="col">Mock customer ID</th><th scope="col">Mock phone ID</th><th scope="col">Reporting time (GMT)</th></tr></thead>
            <tbody>{batch.items.map(({ id, label, snapshot }, index) => <tr key={id} className={selectedIndex === index ? "batch-selected" : undefined}>
              <th scope="row"><button type="button" className="secondary-button" aria-pressed={selectedIndex === index} onClick={() => setSelectedIndex(index)}>{label}</button></th>
              <td>{formatMoney(snapshot.opening)}</td><td>{formatMoney(snapshot.debitTotal)}</td><td>{formatMoney(snapshot.creditTotal)}</td><td>{formatMoney(snapshot.closing)}</td>
              <td>{snapshot.profile.accountNumber}</td><td>{snapshot.profile.customerNumber}</td><td>{snapshot.profile.phone}</td>
              <td>{snapshot.reporting.date} {snapshot.reporting.time}</td>
            </tr>)}</tbody>
          </table>
        </div>
        <p className="muted">Select a test profile to preview its sample document. Reporting times are capped at 5:00 PM GMT.</p>
      </article>}
    </LivePreviewLayout>
  </section>;
}
