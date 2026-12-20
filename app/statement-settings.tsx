"use client";

import { formatMoney } from "./lib/ledger";
import { profileFields, type ReportingTime, type StatementProfile, type StatementSettings, type StatementSnapshot } from "./lib/sample-statement";
import { statementFieldLabels, type StatementFieldMatch } from "./lib/statement-fields";

export type ProfilePreset = { name: string; profile: StatementProfile; reporting: ReportingTime };

export function StatementProfileEditor({ profile, onProfile, reporting, onReporting, presets, onSave, onLoad, onDelete, holderAction }: {
  profile: StatementProfile;
  onProfile: (profile: StatementProfile) => void;
  reporting: ReportingTime;
  onReporting: (reporting: ReportingTime) => void;
  presets: ProfilePreset[];
  onSave: (name: string) => void;
  onLoad: (preset: ProfilePreset) => void;
  onDelete: (name: string) => void;
  holderAction?: { count: number; apply: () => void };
}) {
  return (
    <details className="panel statement-panel">
      <summary>Account profile and reporting time</summary>
      <p>Dates in this section are entered before the month shift. Leave the period blank to use the transaction months.</p>
      <div className="statement-fields">
        {(Object.keys(profileFields) as (keyof StatementProfile)[]).map((key) => {
          const date = key === "periodStart" || key === "periodEnd";
          return <label className="mock-field" key={key}><span>{profileFields[key]}</span>
            {key === "street" || key === "branchAddress" ? <textarea value={profile[key]} rows={2} maxLength={300}
              onChange={(event) => onProfile({ ...profile, [key]: event.currentTarget.value })} />
              : <input type={date ? "date" : "text"} value={profile[key]} maxLength={key === "currency" ? 3 : key === "symbol" ? 8 : 120}
                onChange={(event) => onProfile({ ...profile, [key]: event.currentTarget.value })} />}
          </label>;
        })}
        <label className="mock-field"><span>Reporting date</span><input type="date" value={reporting.date} onChange={(event) => onReporting({ ...reporting, date: event.currentTarget.value })} /></label>
        <label className="mock-field"><span>Reporting time</span><input type="text" placeholder="HH:MM or HH:MM:SS" maxLength={8} value={reporting.time} onChange={(event) => onReporting({ ...reporting, time: event.currentTarget.value })} /></label>
        <label className="mock-field"><span>Reporting timezone</span><input type="text" maxLength={64} list="statement-zones" value={reporting.timezone} onChange={(event) => onReporting({ ...reporting, timezone: event.currentTarget.value })} /></label>
        <datalist id="statement-zones"><option value="GMT" /><option value="Africa/Accra" /><option value="UTC" /></datalist>
      </div>
      {holderAction && <div className="statement-field-actions holder-profile-action">
        <button className="secondary-button" type="button" onClick={holderAction.apply}
          disabled={!holderAction.count || !profile.holder.trim()}>Replace account name in document</button>
        <small>{holderAction.count ? `Update the ${holderAction.count === 1 ? "detected account name in its original position" : `${holderAction.count} detected account name occurrences in their original positions`}.`
          : "No confident match. Open the detected fields or use Manual Find & Replace."}</small>
      </div>}
      <form className="statement-presets" onSubmit={(event) => {
        event.preventDefault();
        const form = event.currentTarget;
        const name = new FormData(form).get("preset")?.toString().trim();
        if (name) { onSave(name); form.reset(); }
      }}>
        <label className="mock-field"><span>Preset name</span><input name="preset" placeholder="e.g. Demo trading account" maxLength={64} required /></label>
        <button className="secondary-button" type="submit">Save profile on this device</button>
      </form>
      {presets.length > 0 && <ul className="statement-preset-list">{presets.map((preset) => <li key={preset.name}>
        <span>{preset.name}</span>
        <button type="button" className="secondary-button" onClick={() => onLoad(preset)}>Use profile</button>
        <button type="button" className="secondary-button" aria-label={`Delete profile ${preset.name}`} onClick={() => onDelete(preset.name)}>Delete</button>
      </li>)}</ul>}
    </details>
  );
}

export function StatementCalculationControls({ settings, onSettings, payroll, defaultOpening, datesOnly = false, fields = [], snapshot }: {
  settings: StatementSettings;
  onSettings: (settings: StatementSettings) => void;
  payroll: boolean;
  defaultOpening: string;
  datesOnly?: boolean;
  fields?: StatementFieldMatch[];
  snapshot?: Pick<StatementSnapshot, "debitTotal" | "creditTotal"> | null;
}) {
  const set = <K extends keyof StatementSettings>(key: K, value: StatementSettings[K]) => onSettings({ ...settings, [key]: value });
  const money = (key: "opening" | "debit" | "credit" | "closing" | "salaryTotal" | "payeeAmount" | "allowances" | "reimbursements" | "deductions", label: string, placeholder = "Optional") => (
    <label className="mock-field"><span>{label}</span><input inputMode="decimal" maxLength={26} value={settings[key]} placeholder={placeholder} onChange={(event) => set(key, event.currentTarget.value)} /></label>
  );
  const summary = (["credit", "debit"] as const).flatMap((field) => {
    const matches = fields.filter((match) => match.field === field);
    return matches.length ? [{ field, matches, total: snapshot?.[`${field}Total`] }] : [];
  });
  return (
    <div className="statement-setting-panels">
      <details className="panel statement-panel" open>
        <summary>{datesOnly ? "Date shift" : "Dates and balance targets"}</summary>
        <div className="statement-fields">
          {!datesOnly && <>
          {money("opening", "Opening balance", defaultOpening)}
          {money("debit", "Target total debits")}
          {money("credit", "Target total credits")}
          {money("closing", "Target closing balance")}
          <label className="mock-field"><span>Adjust unlocked rows</span><select value={settings.strategy} onChange={(event) => set("strategy", event.currentTarget.value as StatementSettings["strategy"])}>
            <option value="proportional">Proportionally</option><option value="equal">Share the difference equally</option><option value="last">Change the final unlocked row on each adjusting side</option>
          </select></label></>}
          <label className="mock-field"><span>Shift by months</span><input type="number" min="-120" max="120" step="1" value={settings.shiftMonths} onChange={(event) => set("shiftMonths", event.currentTarget.value)} /></label>
          <label className="statement-check"><input type="checkbox" checked={settings.preserveMonthEnd} onChange={(event) => set("preserveMonthEnd", event.currentTarget.checked)} /> Preserve month-end dates</label>
        </div>
        {!datesOnly && <p>Set a closing target to adjust eligible debits and credits together. Leave the debit and credit targets blank to let both change. Locked rows and payroll amounts stay fixed.</p>}
        {summary.length > 0 && <section aria-label="Detected transaction summary">
          <p><strong>Detected transaction summary.</strong> {datesOnly ? "The summary amounts stay as printed until the transaction rows can be read."
            : "These values update in the document from the calculated transaction totals."}</p>
          <dl className="ledger-totals statement-totals">{summary.map(({ field, matches, total }) => <div key={field}>
            <dt>{statementFieldLabels[field]}{matches.length > 1 && ` (${matches.length} matches)`}</dt>
            <dd>{total === undefined ? "" : `${formatMoney(total)} · `}<small>Printed {matches[0].original}</small></dd>
          </div>)}</dl>
        </section>}
      </details>
      {payroll && <details className="panel statement-panel" open>
        <summary>Exact salary paid</summary>
        <div className="statement-fields">
          <label className="mock-field"><span>Salary amount</span><select value={settings.salaryMode} onChange={(event) => set("salaryMode", event.currentTarget.value as StatementSettings["salaryMode"])}>
            <option value="rows">Sum the salary rows</option><option value="total">Set the payroll batch total</option><option value="payees">Amount per payee × count</option>
          </select></label>
          {settings.salaryMode === "total" && money("salaryTotal", "Target salary paid", "Enter an amount")}
          {settings.salaryMode === "payees" && <>{money("payeeAmount", "Amount per payee", "Enter an amount")}
            <label className="mock-field"><span>Payee count</span><input inputMode="numeric" maxLength={8} value={settings.payeeCount} onChange={(event) => set("payeeCount", event.currentTarget.value)} /></label></>}
        </div>
        <p>The salary target is the net amount paid across the payroll rows. The breakdown below is included in that amount.</p>
        <div className="statement-fields">{money("allowances", "Allowances")}{money("reimbursements", "Reimbursements")}{money("deductions", "Deductions")}</div>
      </details>}
    </div>
  );
}
