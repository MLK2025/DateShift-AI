"use client";

import { profileFields, type ReportingTime, type StatementProfile, type StatementSettings } from "./lib/sample-statement";

export type ProfilePreset = { name: string; profile: StatementProfile; reporting: ReportingTime };

export function StatementProfileEditor({ profile, onProfile, reporting, onReporting, presets, onSave, onLoad, onDelete }: {
  profile: StatementProfile;
  onProfile: (profile: StatementProfile) => void;
  reporting: ReportingTime;
  onReporting: (reporting: ReportingTime) => void;
  presets: ProfilePreset[];
  onSave: (name: string) => void;
  onLoad: (preset: ProfilePreset) => void;
  onDelete: (name: string) => void;
}) {
  return (
    <details className="panel statement-panel">
      <summary>Account profile and reporting time</summary>
      <p>Dates in this section are entered before the month shift. Leave the period blank to use the transaction months.</p>
      <div className="statement-fields">
        {(Object.keys(profileFields) as (keyof StatementProfile)[]).map((key) => {
          const date = key === "periodStart" || key === "periodEnd";
          return <label className="mock-field" key={key}><span>{profileFields[key]}</span>
            <input type={date ? "date" : "text"} value={profile[key]} maxLength={key === "currency" ? 3 : key === "symbol" ? 8 : 120}
              onChange={(event) => onProfile({ ...profile, [key]: event.currentTarget.value })} />
          </label>;
        })}
        <label className="mock-field"><span>Reporting date</span><input type="date" value={reporting.date} onChange={(event) => onReporting({ ...reporting, date: event.currentTarget.value })} /></label>
        <label className="mock-field"><span>Reporting time</span><input type="text" placeholder="HH:MM or HH:MM:SS" maxLength={8} value={reporting.time} onChange={(event) => onReporting({ ...reporting, time: event.currentTarget.value })} /></label>
        <label className="mock-field"><span>Reporting timezone</span><input type="text" maxLength={64} list="statement-zones" value={reporting.timezone} onChange={(event) => onReporting({ ...reporting, timezone: event.currentTarget.value })} /></label>
        <datalist id="statement-zones"><option value="GMT" /><option value="Africa/Accra" /><option value="UTC" /></datalist>
      </div>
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

export function StatementCalculationControls({ settings, onSettings, payroll, defaultOpening, datesOnly = false }: {
  settings: StatementSettings;
  onSettings: (settings: StatementSettings) => void;
  payroll: boolean;
  defaultOpening: string;
  datesOnly?: boolean;
}) {
  const set = <K extends keyof StatementSettings>(key: K, value: StatementSettings[K]) => onSettings({ ...settings, [key]: value });
  const money = (key: "opening" | "debit" | "credit" | "closing" | "salaryTotal" | "payeeAmount" | "allowances" | "reimbursements" | "deductions", label: string, placeholder = "Optional") => (
    <label className="mock-field"><span>{label}</span><input inputMode="decimal" maxLength={26} value={settings[key]} placeholder={placeholder} onChange={(event) => set(key, event.currentTarget.value)} /></label>
  );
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
            <option value="proportional">Proportionally</option><option value="equal">Share the difference equally</option><option value="last">Change the final unlocked row</option>
          </select></label></>}
          <label className="mock-field"><span>Shift by months</span><input type="number" min="-120" max="120" step="1" value={settings.shiftMonths} onChange={(event) => set("shiftMonths", event.currentTarget.value)} /></label>
          <label className="statement-check"><input type="checkbox" checked={settings.preserveMonthEnd} onChange={(event) => set("preserveMonthEnd", event.currentTarget.checked)} /> Preserve month-end dates</label>
        </div>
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
