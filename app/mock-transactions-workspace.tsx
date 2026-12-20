"use client";

import { useEffect, useEffectEvent, useMemo, useRef, useState } from "react";
import { loadWordExporter, SampleStatementExport, type UploadedExport } from "./sample-ledger-template";
import { StatementCatalog } from "./statement-catalog";
import { StatementFieldReview } from "./statement-field-review";
import { StatementCalculationControls, StatementProfileEditor, type ProfilePreset } from "./statement-settings";
import { ghCatalog, validGhTemplate, type GhTemplate } from "./lib/ghana-descriptions";
import { formatMoney } from "./lib/ledger";
import { generateMockLedger } from "./lib/mock-ledger";
import { generateMockTransactions, type MockPattern } from "./lib/mock-transactions";
import { initialProfile, initialStatementSettings, inputMoney, prepareSampleStatement, sampleTransactionRow, statementHeader, statementReference, statementTotals, type RowEdit, type StatementRow, type StatementSnapshot } from "./lib/sample-statement";
import type { readSampleStatementTemplate } from "./lib/sample-statement-word";
import { findManualFields, holderMatchesForProfile, profileFromFields, uploadedProfile, type FieldEdit, type StatementFieldMatch, type StatementFieldReviewState } from "./lib/statement-fields";
import type { UploadedStatement } from "./lib/uploaded-statement-source";
import type { PdfOcrProgress } from "./lib/pdf-ocr";
import { documentKind, type ReportWorkingPreview, type SessionPreview } from "./lib/document-session";

type Template = Awaited<ReturnType<typeof readSampleStatementTemplate>> & { file: File };
type Library = { presets: ProfilePreset[]; custom: GhTemplate[]; disabled: string[]; excluded: string[] };
const emptyLibrary: Library = { presets: [], custom: [], disabled: [], excluded: [] };
const storageKey = "dateshift-sample-statement-library-v1";
const zero = BigInt(0);
const monthFormat = new Intl.DateTimeFormat("en-GH", { month: "short", year: "numeric", timeZone: "UTC" });

function readLibrary(): Library {
  const saved = JSON.parse(localStorage.getItem(storageKey) ?? "{}") as Partial<Library>;
  return {
    presets: Array.isArray(saved.presets) ? saved.presets.filter((entry) => entry?.name && entry.profile && entry.reporting) : [],
    custom: Array.isArray(saved.custom) ? saved.custom.filter((entry) => entry?.id?.startsWith("custom-")
      && (entry.flow === "credit" || entry.flow === "debit") && typeof entry.text === "string" && validGhTemplate(entry)) : [],
    disabled: Array.isArray(saved.disabled) ? saved.disabled.filter((id) => typeof id === "string") : [],
    excluded: Array.isArray(saved.excluded) ? saved.excluded.filter((id) => typeof id === "string") : [],
  };
}

function templateRows(template: Template, pattern: MockPattern, company: string, batch: number) {
  const plan = generateMockLedger(template.ledger, pattern, company, batch);
  const rows: StatementRow[] = plan.transactions.map((row, index) => {
    const opening = row.category === "Opening balance";
    return {
      id: `template-${index}`, reference: row.reference, date: row.dateValue.toISOString().slice(0, 10), time: opening ? "" : template.times[index],
      description: row.description, category: row.category, flow: opening ? "opening" : row.debit > zero ? "debit" : "credit",
      payroll: row.category === "Payroll", amount: row.debit + row.credit, locked: opening,
    };
  });
  return { rows, opening: plan.opening };
}

export function MockTransactionsWorkspace({ uploadedMode = false, initialFile = null, onFile, onContinue, onWorkingPreview, preserveInput = false, batch, onRegenerate }: {
  uploadedMode?: boolean; initialFile?: File | null; onFile?: (file: File) => void; onContinue?: (preview: SessionPreview, fromActiveFile: boolean) => void;
  batch: number; onRegenerate: () => void; preserveInput?: boolean; onWorkingPreview?: ReportWorkingPreview;
}) {
  const [company, setCompany] = useState("");
  const [generationRequested, setGenerationRequested] = useState(false);
  const [profileEdited, setProfileEdited] = useState(false);
  const [pattern, setPattern] = useState<MockPattern>("salary");
  const [clock] = useState(() => new Date().toISOString());
  const today = clock.slice(0, 10);
  const [profile, setProfile] = useState(initialProfile);
  const [reporting, setReporting] = useState({ date: today, time: clock.slice(11, 19), timezone: "GMT" });
  const [settings, setSettings] = useState(initialStatementSettings);
  const [edits, setEdits] = useState<Record<string, RowEdit>>({});
  const [initialStorage] = useState(() => {
    try { return { library: typeof window === "undefined" ? emptyLibrary : readLibrary(), message: "" }; }
    catch { return { library: emptyLibrary, message: "Saved profiles and descriptions could not be loaded." }; }
  });
  const [library, setLibrary] = useState(initialStorage.library);
  const [storageMessage, setStorageMessage] = useState(initialStorage.message);
  const [mode, setMode] = useState<"generic" | "GH_BANKING">("generic");
  const [template, setTemplate] = useState<Template | null>(null);
  const [uploaded, setUploaded] = useState<UploadedStatement | null>(null);
  const [sourcePreview, setSourcePreview] = useState<File | null>(null);
  const [fieldEdits, setFieldEdits] = useState<Record<string, FieldEdit>>({});
  const [manualFields, setManualFields] = useState<StatementFieldMatch[]>([]);
  const [templateMessage, setTemplateMessage] = useState("");
  const [loadingTemplate, setLoadingTemplate] = useState(false);
  const [forceOcr, setForceOcr] = useState(false);
  const [ocrProgress, setOcrProgress] = useState<PdfOcrProgress | null>(null);
  const inspection = useRef<AbortController | null>(null);
  const templateRequest = useRef(0);
  useEffect(() => () => { inspection.current?.abort(); }, []);
  const [search, setSearch] = useState("");
  const [month, setMonth] = useState("");
  const [type, setType] = useState<"all" | "credit" | "debit" | "payroll">("all");

  const catalog = useMemo(() => [
    ...ghCatalog.map((entry) => ({ ...entry, enabled: !library.disabled.includes(entry.id) })),
    ...library.custom,
  ], [library.disabled, library.custom]);
  const source = useMemo(() => {
    try {
      if (uploadedMode || (uploaded && !generationRequested)) return { rows: uploaded?.ledger?.rows ?? [], opening: uploaded?.ledger?.opening ?? zero, error: "" };
      return { ...(template ? templateRows(template, pattern, company, batch) : {
        rows: generateMockTransactions(pattern, company, batch, new Date(`${today}T00:00:00Z`))
          .map((row, index) => ({ ...sampleTransactionRow(row), id: `generated-${index}` })),
        opening: zero,
      }), error: "" };
    } catch (error) {
      return { rows: [], opening: zero, error: error instanceof Error ? error.message : "The template could not supply sample rows." };
    }
  }, [template, today, pattern, company, batch, uploaded, uploadedMode, generationRequested]);
  const payroll = uploadedMode || (uploaded && !generationRequested) ? source.rows.some((row) => edits[row.id]?.payroll ?? row.payroll) : pattern === "salary";

  const calculation = useMemo<{ snapshot: StatementSnapshot | null; error: string }>(() => {
    try {
      if (!source.rows.length) {
        if (uploaded) uploadedProfile(profile, reporting, settings);
        return { snapshot: null, error: source.error };
      }
      return {
        snapshot: prepareSampleStatement({
          rows: source.rows, opening: source.opening, edits, profile, reporting,
          settings: payroll ? settings : { ...settings, salaryMode: "rows", allowances: "", reimbursements: "", deductions: "" },
          descriptions: mode === "GH_BANKING" ? { templates: catalog, excluded: library.excluded, company: company || profile.holder, batch } : undefined,
        }),
        error: "",
      };
    } catch (failure) {
      return { snapshot: null, error: failure instanceof Error ? failure.message : "Check the statement values." };
    }
  }, [source, edits, profile, reporting, settings, payroll, mode, catalog, library.excluded, company, batch, uploaded]);

  const { snapshot, error } = calculation;
  const reviewSource = uploadedMode || !generationRequested ? uploaded ?? template : template;
  const reviewedSource = useMemo(() => reviewSource && { blocks: reviewSource.blocks, fields: [...reviewSource.fields, ...manualFields] }, [reviewSource, manualFields]);
  const holders = useMemo(() => reviewedSource ? holderMatchesForProfile(reviewedSource.fields) : [], [reviewedSource]);
  const uploadExport = useMemo<UploadedExport | undefined>(() => uploaded && reviewedSource && (uploadedMode || !generationRequested) ? {
    source: { ...uploaded, fields: reviewedSource.fields }, edits: fieldEdits, profile, reporting, settings,
  } : undefined, [uploaded, reviewedSource, fieldEdits, profile, reporting, settings, uploadedMode, generationRequested]);
  const templateReview = useMemo<StatementFieldReviewState | undefined>(() => template && reviewedSource
    ? { fields: reviewedSource.fields, edits: fieldEdits } : undefined, [template, reviewedSource, fieldEdits]);
  const reviewed = reviewSource && !error ? uploadedProfile(profile, reporting, settings, snapshot) : { profile, reporting };
  const visibleRows = snapshot?.rows ?? source.rows;
  const originalDates = new Map(source.rows.map((row) => [row.id, row.date]));
  const months = Array.from(new Set(visibleRows.map((row) => row.date.slice(0, 7)))).sort();
  const query = search.trim().toLowerCase();
  const filtered = visibleRows.filter((row) =>
    (!month || row.date.startsWith(month)) && (type === "all" || (type === "payroll" ? row.payroll : row.flow === type))
    && (!query || `${row.description} ${row.reference} ${row.category}`.toLowerCase().includes(query)),
  );

  function saveLibrary(next: Library, status = "") {
    setLibrary(next);
    try { localStorage.setItem(storageKey, JSON.stringify(next)); setStorageMessage(status); }
    catch { setStorageMessage("Browser storage is unavailable. Changes are kept for this session."); }
  }

  function updateRow(id: string, edit: RowEdit) {
    setEdits((current) => ({ ...current, [id]: { ...current[id], ...edit } }));
  }

  async function selectTemplate(file?: File, allPages = forceOcr, shared = false) {
    if (!file) return;
    inspection.current?.abort();
    const request = ++templateRequest.current;
    setTemplateMessage("");
    setLoadingTemplate(false);
    setOcrProgress(null);
    if (!(uploadedMode ? /\.(docx|pdf)$/i : /\.docx$/i).test(file.name) || (!shared && file.size > 25 * 1024 * 1024)) {
      setTemplateMessage(uploadedMode ? "Choose a Word or PDF document up to 25 MB." : "Choose a Word .docx template up to 25 MB.");
      return;
    }
    setLoadingTemplate(true);
    setSourcePreview(file);
    const controller = new AbortController();
    inspection.current = controller;
    try {
      if (uploadedMode) {
        setUploaded(null);
        setManualFields([]);
        setFieldEdits({});
        const { inspectUploadedStatement } = await import("./lib/uploaded-statement-source");
        const data = await inspectUploadedStatement(file, undefined, {
          mode: allPages ? "all" : "auto", signal: controller.signal,
          onProgress: (progress) => { if (!controller.signal.aborted && request === templateRequest.current) setOcrProgress(progress); },
        });
        if (controller.signal.aborted || request !== templateRequest.current) return;
        const detected = profileFromFields(data.fields, { ...initialProfile, currency: data.ledger?.currency || "GHS" });
        setUploaded(data);
        setProfile(detected.profile);
        setReporting(detected.reporting ?? { date: today, time: clock.slice(11, 19), timezone: "GMT" });
        setSettings(initialStatementSettings);
        setFieldEdits({});
      } else {
        setTemplate(null);
        const { readSampleStatementTemplate } = await loadWordExporter();
        const data = await readSampleStatementTemplate(file);
        if (controller.signal.aborted || request !== templateRequest.current) return;
        const detected = profileFromFields(data.fields, { ...initialProfile, currency: data.ledger.currency || "GHS" });
        setTemplate({ ...data, file });
        if (preserveInput) {
          const { inspectUploadedStatement } = await import("./lib/uploaded-statement-source");
          const existing = await inspectUploadedStatement(file);
          if (controller.signal.aborted || request !== templateRequest.current) return;
          setUploaded(existing);
          setProfile(profileFromFields(existing.fields, { ...initialProfile, currency: data.ledger.currency || "GHS" }).profile);
        } else {
          setUploaded(null);
          setProfile({ ...detected.profile, periodStart: "", periodEnd: "" });
        }
        setReporting(detected.reporting ?? { date: today, time: clock.slice(11, 19), timezone: "GMT" });
        setManualFields([]);
        setFieldEdits({});
      }
      setEdits({});
      setProfileEdited(false);
      setGenerationRequested(false);
      setMonth("");
    } catch (error) {
      if (request === templateRequest.current && !controller.signal.aborted) setTemplateMessage(error instanceof Error ? error.message : "The document could not be read.");
    } finally {
      if (request === templateRequest.current) { setLoadingTemplate(false); setOcrProgress(null); inspection.current = null; }
    }
  }

  const openSharedFile = useEffectEvent((file: File) => { void selectTemplate(file, false, true); });
  useEffect(() => {
    if (!initialFile || !(uploadedMode || documentKind(initialFile.name) === "docx")) return;
    const timer = window.setTimeout(() => openSharedFile(initialFile), 0);
    return () => window.clearTimeout(timer);
  }, [initialFile, uploadedMode]);

  function chooseFile(file?: File) {
    if (!file) return;
    const kind = documentKind(file.name);
    if (!kind || (!uploadedMode && kind !== "docx") || file.size > 25 * 1024 * 1024) {
      setTemplateMessage(uploadedMode ? "Choose a Word or PDF document up to 25 MB." : "Choose a Word .docx template up to 25 MB.");
      return;
    }
    if (onFile) onFile(file);
    else void selectTemplate(file);
  }

  function saveDescription(entry: GhTemplate) {
    saveLibrary({ ...library, custom: [...library.custom.filter(({ id }) => id !== entry.id), entry] });
  }

  function addManualMatches(query: string, replacement: string) {
    if (!reviewedSource) return 0;
    const matches = findManualFields(reviewedSource.blocks, query, reviewedSource.fields);
    setManualFields((current) => [...current, ...matches]);
    if (replacement) setFieldEdits((current) => ({ ...current, ...Object.fromEntries(matches.map(({ id }) => [id, { approved: false, value: replacement }])) }));
    return matches.length;
  }

  const changed = generationRequested || profileEdited || Object.keys(edits).length > 0
    || Object.values(fieldEdits).some((edit) => edit.approved) || mode === "GH_BANKING"
    || JSON.stringify(settings) !== JSON.stringify(initialStatementSettings);

  return (
    <section className="mock-workspace" aria-label={uploadedMode ? "Uploaded statement editor" : "Mock transaction generator"}>
      <SampleStatementExport snapshot={loadingTemplate ? null : snapshot} file={template?.file ?? null} uploaded={uploadExport}
        templateReview={templateReview} sourcePreview={sourcePreview} onContinue={onContinue} onWorkingPreview={onWorkingPreview} changed={changed}
        disabled={loadingTemplate || Boolean(error) || Boolean(!uploadedMode && (sourcePreview || initialFile) && !template && (!generationRequested || documentKind(initialFile?.name ?? "") === "pdf"))} disabledReason={error || (!uploadedMode && initialFile && documentKind(initialFile.name) === "pdf" ? "Convert the shared PDF to Word to use this template." : "") || (changed && !loadingTemplate && !snapshot && !uploadExport ? templateMessage || "Choose a compatible statement before carrying over changes." : "")}>
      {!uploadedMode && <article className="panel mock-controls" id="how-it-works">
        <label className="mock-field"><span>Placeholder company name</span><input value={company} maxLength={64} placeholder="Example Company" onChange={(event) => { setGenerationRequested(true); setCompany(event.currentTarget.value); }} /></label>
        <fieldset className="mock-pattern"><legend>Sample pattern</legend><div>
          <label><input type="radio" name="mockPattern" checked={pattern === "salary"} onChange={() => { setGenerationRequested(true); setPattern("salary"); onRegenerate(); setEdits({}); setMonth(""); }} /> Salary structured</label>
          <label><input type="radio" name="mockPattern" checked={pattern === "non-salary"} onChange={() => { setGenerationRequested(true); setPattern("non-salary"); onRegenerate(); setEdits({}); setMonth(""); }} /> Non-salary structured</label>
        </div></fieldset>
        <button type="button" className="primary-button" onClick={() => { setGenerationRequested(true); onRegenerate(); setMonth(""); }}>Regenerate samples</button>
      </article>}
      <article className="panel mock-table sample-template-controls" id={uploadedMode ? "how-it-works" : undefined}>
        <div className="mock-table-heading"><div><h2>Statement source</h2><p>{uploadedMode
          ? "Choose a Word document or a PDF, including scanned statements. OCR runs on your device. Review detected fields and transactions before preparing a SAMPLE copy."
          : "Start with generated rows or upload a Word ledger template to detect, edit, and approve fields while generating sample transactions."}</p></div></div>
        <div className="sample-template-fields">
          <label className="mock-field"><span>{uploadedMode ? "Word or PDF statement" : "Word template"}</span>
            <input type="file" accept={uploadedMode ? ".docx,.pdf,application/pdf" : ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
            onChange={(event) => { chooseFile(event.currentTarget.files?.[0]); event.currentTarget.value = ""; }} /></label>
          {uploadedMode && <label className="statement-check"><input type="checkbox" checked={forceOcr} disabled={loadingTemplate}
            onChange={(event) => setForceOcr(event.currentTarget.checked)} /> Use OCR on every PDF page when re-reading</label>}
          {uploadedMode && loadingTemplate && <button type="button" className="secondary-button" onClick={() => inspection.current?.abort()}>Cancel reading</button>}
          {!uploadedMode && (sourcePreview || loadingTemplate) && <button type="button" className="secondary-button" onClick={() => {
            inspection.current?.abort();
            setUploaded(null); setGenerationRequested(true);
            onRegenerate();
            templateRequest.current++; setLoadingTemplate(false); setTemplate(null); setSourcePreview(null); setTemplateMessage(""); setEdits({}); setMonth("");
            setManualFields([]); setFieldEdits({}); setProfile(initialProfile);
            setReporting({ date: today, time: clock.slice(11, 19), timezone: "GMT" });
          }}>Use generated rows</button>}
          {uploadedMode && sourcePreview && !loadingTemplate && <button type="button" className="secondary-button"
            onClick={() => void selectTemplate(sourcePreview, forceOcr, true)}>Re-read shared document</button>}
        </div>
        {loadingTemplate && <p role="status">{ocrProgress
          ? `${ocrProgress.stage === "recognizing" ? "Running OCR on" : "Reading"} page ${ocrProgress.page} of ${ocrProgress.pages}…`
          : "Reading the document…"}{ocrProgress?.stage === "recognizing" && <progress aria-label="OCR progress on this page" max={1} value={ocrProgress.fraction} />}</p>}
        {uploaded && <p>Using <strong>{uploaded.file.name}</strong></p>}
        {!!uploaded?.pdf?.extraction.ocrPages?.length && <p className="notice" role="status">OCR read {uploaded.pdf.extraction.ocrPages.length} page(s) and detected {uploaded.ledger?.rows.length ?? 0} transaction(s). Compare the account details, dates, and amounts against the scan. OCR can misread text or miss rows.</p>}
        {uploaded?.ledgerMessage && <p className="notice" role="status">{uploaded.ledgerMessage}</p>}
        {template && <p>Using <strong>{template.file.name}</strong></p>}
        {templateMessage && <p className="notice" role="alert">{templateMessage}</p>}
      </article>

      {(!uploadedMode || uploaded) && <>
      <StatementProfileEditor profile={profile} onProfile={(value) => { setProfileEdited(true); setProfile(value); }} reporting={reporting} onReporting={(value) => { setProfileEdited(true); setReporting(value); }} presets={library.presets}
        holderAction={reviewSource ? { count: holders.length, apply: () => {
          const value = profile.holder.trim();
          if (!value || !holders.length) return;
          setFieldEdits((current) => ({ ...current, ...Object.fromEntries(holders.map(({ id }) => [id, { approved: true, value }])) }));
        } } : undefined}
        onSave={(name) => saveLibrary({ ...library, presets: [...library.presets.filter((preset) => preset.name !== name), { name, profile, reporting }] }, `Saved ${name} on this device.`)}
        onLoad={(preset) => { setProfileEdited(true); setProfile({ ...initialProfile, ...preset.profile }); setReporting(preset.reporting); setStorageMessage(`Loaded ${preset.name}.`); }}
        onDelete={(name) => saveLibrary({ ...library, presets: library.presets.filter((preset) => preset.name !== name) }, `Deleted ${name}.`)} />
      {reviewedSource && <StatementFieldReview fields={reviewedSource.fields} edits={fieldEdits} onEdits={setFieldEdits}
        profile={reviewed.profile} reporting={reviewed.reporting} onFind={addManualMatches} />}
      <StatementCalculationControls settings={settings} onSettings={setSettings} payroll={payroll} defaultOpening={formatMoney(source.opening)}
        datesOnly={Boolean(uploaded && !uploaded.ledger)} fields={reviewSource?.fields} snapshot={snapshot} />
      {(!uploadedMode || uploaded?.ledger) && <StatementCatalog mode={mode} onMode={setMode} templates={catalog} excluded={library.excluded}
        onExcluded={(excluded) => saveLibrary({ ...library, excluded })}
        onSave={saveDescription} onDelete={(entry) => saveLibrary({ ...library, custom: library.custom.filter(({ id }) => id !== entry.id) })}
        onToggle={(entry) => entry.id.startsWith("gh-")
          ? saveLibrary({ ...library, disabled: entry.enabled ? [...library.disabled, entry.id] : library.disabled.filter((id) => id !== entry.id) })
          : saveDescription({ ...entry, enabled: !entry.enabled })} />}
      {storageMessage && <p className="statement-message" role="status">{storageMessage}</p>}
      {error && !visibleRows.length && <p className="notice" role="alert">{error}</p>}
      {visibleRows.length > 0 && <article className="panel mock-table">
        <div className="mock-table-heading">
          <div><h2>Review and edit transactions</h2><p>Editing an amount locks it. Unlock it to include it in future recalculations. Date and time inputs show values before the month shift.</p></div>
          <span className="statement-sample">SAMPLE</span>
        </div>
        {error && <p className="notice" role="alert">{error}</p>}
        {snapshot && <>
          <dl className="statement-metadata">{statementHeader(snapshot).map(([label, value]) => <div key={label}><dt>{label}</dt><dd>{value}</dd></div>)}</dl>
          <dl className="ledger-totals statement-totals">{statementTotals(snapshot).map(([label, value]) => <div key={label}><dt>{label}</dt><dd>{value}</dd></div>)}</dl>
        </>}
        <div className="mock-filters">
          <label className="mock-field"><span>Search descriptions or references</span><input type="search" value={search} onChange={(event) => setSearch(event.currentTarget.value)} placeholder="Search samples" /></label>
          <label className="mock-field"><span>Month</span><select value={month} onChange={(event) => setMonth(event.currentTarget.value)}><option value="">All months</option>
            {months.map((value) => <option key={value} value={value}>{monthFormat.format(new Date(`${value}-01T00:00:00Z`))}</option>)}</select></label>
          <label className="mock-field"><span>Transaction type</span><select value={type} onChange={(event) => setType(event.currentTarget.value as typeof type)}>
            <option value="all">All transactions</option><option value="credit">Credits</option><option value="debit">Debits</option><option value="payroll">Payroll only</option>
          </select></label>
          {(search || month || type !== "all") && <button type="button" className="secondary-button" onClick={() => { setSearch(""); setMonth(""); setType("all"); }}>Clear filters</button>}
        </div>
        <p className="mock-row-count" role="status">Showing {filtered.length} of {visibleRows.length} sample rows</p>
        {/* eslint-disable-next-line jsx-a11y/no-noninteractive-tabindex -- Make the scrollable table accessible by keyboard. */}
        <div className="ledger-table-scroll mock-table-scroll statement-table" role="region" aria-label="Editable sample transactions" tabIndex={0}>
          <table><thead><tr><th scope="col">Date and time</th><th scope="col">Description</th><th scope="col">Category</th><th scope="col">Amount</th><th scope="col">Locked</th><th scope="col">Debit</th><th scope="col">Credit</th><th scope="col">Balance</th></tr></thead>
            <tbody>{filtered.length ? filtered.map((row) => {
              const edit = edits[row.id];
              const reference = row.reference || row.id;
              const referenceNote = statementReference(row);
              const locked = edit?.locked ?? row.locked;
              const originalDate = edit?.date ?? originalDates.get(row.id) ?? row.date;
              const sourceSlots = uploaded?.pdf?.slots[Number(row.id.replace("uploaded-", ""))];
              const lowConfidence = sourceSlots && Object.values(sourceSlots).some((slot) => (slot.ocrConfidence ?? 100) < 75);
              return <tr key={row.id}>
                <td><div className="statement-row-time">
                  <input aria-label={`Date for ${reference}`} type="date" value={originalDate} onChange={(event) => updateRow(row.id, { date: event.currentTarget.value })} />
                  <input aria-label={`Time for ${reference}`} type="text" maxLength={8} placeholder="HH:MM[:SS]" value={edit?.time ?? row.time} onChange={(event) => updateRow(row.id, { time: event.currentTarget.value })} />
                  {snapshot && row.date !== originalDate && <small>{row.date} after shift</small>}
                </div></td>
                <td><input aria-label={`Description for ${reference}`} value={edit?.description ?? row.description} maxLength={220} onChange={(event) => updateRow(row.id, { description: event.currentTarget.value })} />
                  {(referenceNote || lowConfidence) && <small>{[referenceNote, lowConfidence && "Low OCR confidence: check this row"].filter(Boolean).join(" · ")}</small>}</td>
                <td>{uploadedMode && row.flow === "credit"
                  ? <label className="statement-check"><input aria-label={`Payroll credit for ${reference || row.id}`} type="checkbox"
                    checked={edit?.payroll ?? row.payroll} onChange={(event) => updateRow(row.id, { payroll: event.currentTarget.checked })} /> Payroll</label>
                  : row.category}</td>
                <td>{row.flow === "opening" ? "—" : <input className="statement-amount" aria-label={`Set ${row.flow} amount for ${reference}`} inputMode="decimal" maxLength={26}
                  value={(locked || !snapshot) && edit?.amount !== undefined ? edit.amount : inputMoney(row.amount)}
                  onChange={(event) => updateRow(row.id, { amount: event.currentTarget.value, locked: true, flow: row.flow === "opening" ? undefined : row.flow })} />}</td>
                <td><input type="checkbox" aria-label={`Lock amount for ${reference}`} disabled={row.flow === "opening"} checked={locked}
                  onChange={(event) => updateRow(row.id, { locked: event.currentTarget.checked, amount: inputMoney(row.amount), flow: row.flow === "opening" ? undefined : row.flow })} /></td>
                <td className="mock-amount">{row.flow === "debit" ? formatMoney(row.amount) : "—"}</td>
                <td className="mock-amount">{row.flow === "credit" ? formatMoney(row.amount) : "—"}</td>
                <td className="mock-amount">{"balance" in row ? formatMoney(row.balance as bigint) : "—"}</td>
              </tr>;
            }) : <tr><td colSpan={8}>No sample transactions match these filters.</td></tr>}</tbody>
          </table>
        </div>
      </article>}
      </>}
      </SampleStatementExport>
    </section>
  );
}
