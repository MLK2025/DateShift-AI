"use client";

import { useMemo, useRef, useState } from "react";
import { loadWordExporter, SampleStatementExport, type UploadedExport } from "./sample-ledger-template";
import { StatementCatalog } from "./statement-catalog";
import { StatementFieldReview } from "./statement-field-review";
import { StatementCalculationControls, StatementProfileEditor, type ProfilePreset } from "./statement-settings";
import { ghCatalog, validGhTemplate, type GhTemplate } from "./lib/ghana-descriptions";
import { formatMoney } from "./lib/ledger";
import { generateMockLedger } from "./lib/mock-ledger";
import { generateMockTransactions, type MockPattern } from "./lib/mock-transactions";
import { initialProfile, initialStatementSettings, inputMoney, prepareSampleStatement, sampleTransactionRow, statementHeader, statementTotals, type RowEdit, type StatementRow, type StatementSnapshot } from "./lib/sample-statement";
import type { readSampleStatementTemplate } from "./lib/sample-statement-word";
import { profileFromFields, uploadedProfile, type FieldEdit } from "./lib/statement-fields";
import type { UploadedStatement } from "./lib/uploaded-statement-source";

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

export function MockTransactionsWorkspace({ uploadedMode = false, initialFile = null }: { uploadedMode?: boolean; initialFile?: File | null }) {
  const [company, setCompany] = useState("");
  const [pattern, setPattern] = useState<MockPattern>("salary");
  const [batch, setBatch] = useState(1);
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
  const [fieldEdits, setFieldEdits] = useState<Record<string, FieldEdit>>({});
  const [templateMessage, setTemplateMessage] = useState("");
  const [loadingTemplate, setLoadingTemplate] = useState(false);
  const templateRequest = useRef(0);
  const [search, setSearch] = useState("");
  const [month, setMonth] = useState("");
  const [type, setType] = useState<"all" | "credit" | "debit" | "payroll">("all");

  const catalog = useMemo(() => [
    ...ghCatalog.map((entry) => ({ ...entry, enabled: !library.disabled.includes(entry.id) })),
    ...library.custom,
  ], [library.disabled, library.custom]);
  const source = useMemo(() => {
    try {
      if (uploadedMode) return { rows: uploaded?.ledger?.rows ?? [], opening: uploaded?.ledger?.opening ?? zero, error: "" };
      return { ...(template ? templateRows(template, pattern, company, batch) : {
        rows: generateMockTransactions(pattern, company, batch, new Date(`${today}T00:00:00Z`))
          .map((row, index) => ({ ...sampleTransactionRow(row), id: `generated-${index}` })),
        opening: zero,
      }), error: "" };
    } catch (error) {
      return { rows: [], opening: zero, error: error instanceof Error ? error.message : "The template could not supply sample rows." };
    }
  }, [template, today, pattern, company, batch, uploaded, uploadedMode]);
  const payroll = uploadedMode ? source.rows.some((row) => edits[row.id]?.payroll ?? row.payroll) : pattern === "salary";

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
  const uploadExport = useMemo<UploadedExport | undefined>(() => uploaded ? {
    source: uploaded, edits: fieldEdits, profile, reporting, settings,
  } : undefined, [uploaded, fieldEdits, profile, reporting, settings]);
  const reviewed = uploaded && !error ? uploadedProfile(profile, reporting, settings, snapshot) : { profile, reporting };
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

  async function selectTemplate(file?: File) {
    const request = ++templateRequest.current;
    setTemplateMessage("");
    setLoadingTemplate(false);
    if (!file) return;
    if (!(uploadedMode ? /\.(docx|pdf)$/i : /\.docx$/i).test(file.name) || file.size > 25 * 1024 * 1024) {
      setTemplateMessage(uploadedMode ? "Choose a Word or text-based PDF document up to 25 MB." : "Choose a Word .docx template up to 25 MB.");
      return;
    }
    setLoadingTemplate(true);
    try {
      if (uploadedMode) {
        const { inspectUploadedStatement } = await import("./lib/uploaded-statement-source");
        const data = await inspectUploadedStatement(file);
        if (request !== templateRequest.current) return;
        const detected = profileFromFields(data.fields, { ...initialProfile, currency: data.ledger?.currency || "GHS" });
        setUploaded(data);
        setProfile(detected.profile);
        setReporting(detected.reporting ?? { date: today, time: clock.slice(11, 19), timezone: "GMT" });
        setSettings(initialStatementSettings);
        setFieldEdits({});
      } else {
        const { readSampleStatementTemplate } = await loadWordExporter();
        const data = await readSampleStatementTemplate(file);
        if (request !== templateRequest.current) return;
        setTemplate({ ...data, file });
      }
      setEdits({});
      setMonth("");
    } catch (error) {
      if (request === templateRequest.current) setTemplateMessage(error instanceof Error ? error.message : "The Word template could not be read.");
    } finally {
      if (request === templateRequest.current) setLoadingTemplate(false);
    }
  }

  function saveDescription(entry: GhTemplate) {
    saveLibrary({ ...library, custom: [...library.custom.filter(({ id }) => id !== entry.id), entry] });
  }

  return (
    <section className="mock-workspace" aria-label={uploadedMode ? "Uploaded statement editor" : "Mock transaction generator"}>
      {!uploadedMode && <article className="panel mock-controls" id="how-it-works">
        <label className="mock-field"><span>Placeholder company name</span><input value={company} maxLength={64} placeholder="Example Company" onChange={(event) => setCompany(event.currentTarget.value)} /></label>
        <fieldset className="mock-pattern"><legend>Sample pattern</legend><div>
          <label><input type="radio" name="mockPattern" checked={pattern === "salary"} onChange={() => { setPattern("salary"); setEdits({}); setMonth(""); }} /> Salary structured</label>
          <label><input type="radio" name="mockPattern" checked={pattern === "non-salary"} onChange={() => { setPattern("non-salary"); setEdits({}); setMonth(""); }} /> Non-salary structured</label>
        </div></fieldset>
        <button type="button" className="primary-button" onClick={() => { setBatch((value) => value + 1); setMonth(""); }}>Regenerate samples</button>
      </article>}
      <article className="panel mock-table sample-template-controls" id={uploadedMode ? "how-it-works" : undefined}>
        <div className="mock-table-heading"><div><h2>Statement source</h2><p>{uploadedMode
          ? "Choose a Word document or text-based PDF. Review its detected account details and any transaction table before preparing a SAMPLE copy."
          : "Start with generated rows or use a Word ledger template with date, description, debit, credit, and balance columns."}</p></div></div>
        <div className="sample-template-fields">
          <label className="mock-field"><span>{uploadedMode ? "Word or PDF statement" : "Word template"}</span>
            <input type="file" accept={uploadedMode ? ".docx,.pdf,application/pdf" : ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
            onChange={(event) => { void selectTemplate(event.currentTarget.files?.[0]); event.currentTarget.value = ""; }} /></label>
          {!uploadedMode && (template || loadingTemplate) && <button type="button" className="secondary-button" onClick={() => {
            templateRequest.current++; setLoadingTemplate(false); setTemplate(null); setTemplateMessage(""); setEdits({}); setMonth("");
          }}>Use generated rows</button>}
          {uploadedMode && initialFile && !uploaded && <button type="button" className="secondary-button" disabled={loadingTemplate}
            onClick={() => void selectTemplate(initialFile)}>Inspect {initialFile.name}</button>}
        </div>
        {loadingTemplate && <p role="status">Reading the document…</p>}
        {uploaded && <p>Using <strong>{uploaded.file.name}</strong></p>}
        {uploaded?.ledgerMessage && <p className="notice" role="status">{uploaded.ledgerMessage}</p>}
        {template && <p>Using <strong>{template.file.name}</strong></p>}
        {templateMessage && <p className="notice" role="alert">{templateMessage}</p>}
      </article>

      {(!uploadedMode || uploaded) && <>
      <StatementProfileEditor profile={profile} onProfile={setProfile} reporting={reporting} onReporting={setReporting} presets={library.presets}
        onSave={(name) => saveLibrary({ ...library, presets: [...library.presets.filter((preset) => preset.name !== name), { name, profile, reporting }] }, `Saved ${name} on this device.`)}
        onLoad={(preset) => { setProfile({ ...initialProfile, ...preset.profile }); setReporting(preset.reporting); setStorageMessage(`Loaded ${preset.name}.`); }}
        onDelete={(name) => saveLibrary({ ...library, presets: library.presets.filter((preset) => preset.name !== name) }, `Deleted ${name}.`)} />
      {uploaded && <StatementFieldReview fields={uploaded.fields} edits={fieldEdits} onEdits={setFieldEdits} profile={reviewed.profile} reporting={reviewed.reporting} />}
      <StatementCalculationControls settings={settings} onSettings={setSettings} payroll={payroll} defaultOpening={formatMoney(source.opening)} datesOnly={Boolean(uploaded && !uploaded.ledger)} />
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
          <div><h2>Sample statement preview</h2><p>Editing an amount locks it. Unlock it to include it in future recalculations. Date and time inputs show values before the month shift.</p></div>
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
              const locked = edit?.locked ?? row.locked;
              const originalDate = edit?.date ?? originalDates.get(row.id) ?? row.date;
              return <tr key={row.id}>
                <td><div className="statement-row-time">
                  <input aria-label={`Date for ${reference}`} type="date" value={originalDate} onChange={(event) => updateRow(row.id, { date: event.currentTarget.value })} />
                  <input aria-label={`Time for ${reference}`} type="text" maxLength={8} placeholder="HH:MM[:SS]" value={edit?.time ?? row.time} onChange={(event) => updateRow(row.id, { time: event.currentTarget.value })} />
                  {snapshot && row.date !== originalDate && <small>{row.date} after shift</small>}
                </div></td>
                <td><input aria-label={`Description for ${reference}`} value={edit?.description ?? row.description} maxLength={220} onChange={(event) => updateRow(row.id, { description: event.currentTarget.value })} /><small>{reference}</small></td>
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
      <SampleStatementExport snapshot={loadingTemplate ? null : snapshot} file={template?.file ?? null} uploaded={uploadExport}
        disabled={loadingTemplate || Boolean(error)} />
      </>}
    </section>
  );
}
