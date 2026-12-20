"use client";

import { useState } from "react";
import { ghCategories, ghCategoryKey, ghTokens, validGhTemplate, type GhTemplate } from "./lib/ghana-descriptions";
import type { MockFlow } from "./lib/mock-transactions";

const empty = { id: "", flow: "credit", category: "Payroll", text: "", enabled: true } satisfies GhTemplate;

export function StatementCatalog({ mode, onMode, templates, excluded, onExcluded, onSave, onToggle, onDelete }: {
  mode: "generic" | "GH_BANKING";
  onMode: (mode: "generic" | "GH_BANKING") => void;
  templates: GhTemplate[];
  excluded: string[];
  onExcluded: (value: string[]) => void;
  onSave: (value: GhTemplate) => void;
  onToggle: (value: GhTemplate) => void;
  onDelete: (value: GhTemplate) => void;
}) {
  const [entry, setEntry] = useState<GhTemplate>(empty);
  const [filter, setFilter] = useState<"all" | MockFlow>("all");
  const [error, setError] = useState("");
  return (
    <details className="panel statement-panel">
      <summary>Transaction descriptions</summary>
      <label className="mock-field statement-mode"><span>Description preset</span><select value={mode} onChange={(event) => onMode(event.currentTarget.value as typeof mode)}>
        <option value="generic">Generic</option><option value="GH_BANKING">GH_BANKING</option>
      </select></label>
      <p>GH_BANKING gives each generated transaction a unique synthetic reference. Use {"{reference}"} to place it in a template, or DateShift adds it at the end. Rows without an enabled template keep their current descriptions.</p>
      <fieldset className="statement-categories"><legend>Categories to generate</legend>
        {(["credit", "debit"] as const).map((flow) => <div key={flow}>
          <strong>{flow === "credit" ? "Credits" : "Debits"}</strong>
          {ghCategories[flow].map((category) => {
            const key = ghCategoryKey(flow, category);
            return <label key={key} className="statement-check"><input type="checkbox" checked={!excluded.includes(key)} onChange={(event) => onExcluded(event.currentTarget.checked ? excluded.filter((item) => item !== key) : [...excluded, key])} />{category}</label>;
          })}
        </div>)}
      </fieldset>
      <details className="statement-catalog-list">
        <summary>Manage description templates</summary>
        <label className="mock-field statement-mode"><span>Show templates for</span><select value={filter} onChange={(event) => setFilter(event.currentTarget.value as typeof filter)}>
          <option value="all">Credits and debits</option><option value="credit">Credits</option><option value="debit">Debits</option>
        </select></label>
        <ul>{templates.filter(({ flow }) => filter === "all" || flow === filter).map((template) => <li key={template.id}>
          <label className="statement-check"><input type="checkbox" checked={template.enabled} onChange={() => onToggle(template)} />
            <span><strong>{template.category} · {template.flow}</strong><br />{template.text}</span></label>
          {!template.id.startsWith("gh-") && <div>
            <button type="button" className="secondary-button" onClick={() => { setEntry(template); setError(""); }}>Edit</button>
            <button type="button" className="secondary-button" onClick={() => { onDelete(template); if (entry.id === template.id) setEntry(empty); }}>Delete</button>
          </div>}
        </li>)}</ul>
      </details>
      <form className="statement-catalog-form" onSubmit={(event) => {
        event.preventDefault();
        if (!validGhTemplate(entry)) { setError("Enter a description and use only the listed tokens in braces."); return; }
        onSave({ ...entry, id: entry.id || `custom-${crypto.randomUUID()}`, text: entry.text.trim() });
        setEntry(empty);
        setError("");
      }}>
        <div className="statement-fields">
          <label className="mock-field"><span>Direction</span><select value={entry.flow} onChange={(event) => {
            const flow = event.currentTarget.value as MockFlow;
            setEntry({ ...entry, flow, category: ghCategories[flow][0] });
          }}><option value="credit">Credit</option><option value="debit">Debit</option></select></label>
          <label className="mock-field"><span>Category</span><select value={entry.category} onChange={(event) => setEntry({ ...entry, category: event.currentTarget.value })}>
            {ghCategories[entry.flow].map((category) => <option key={category}>{category}</option>)}
          </select></label>
          <label className="mock-field"><span>Custom description</span><input value={entry.text} maxLength={160} required placeholder="GIP Inward {reference} {company}" onChange={(event) => setEntry({ ...entry, text: event.currentTarget.value })} /></label>
        </div>
        <p>Available tokens {ghTokens.map((token) => `{${token}}`).join(", ")}</p>
        <button type="submit" className="secondary-button">{entry.id ? "Save template" : "Add template"}</button>
        {entry.id && <button type="button" className="secondary-button" onClick={() => { setEntry(empty); setError(""); }}>Cancel edit</button>}
        {error && <p role="alert" className="notice">{error}</p>}
      </form>
    </details>
  );
}
