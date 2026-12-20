"use client";

import { useId, useState } from "react";
import { fieldReplacement, holderMatchesForProfile, profileFieldValue, statementFieldLabels, type FieldEdit, type StatementFieldMatch } from "./lib/statement-fields";
import type { ReportingTime, StatementProfile } from "./lib/sample-statement";

function FieldGroup({ matches, edits, update, profile, reporting }: {
  matches: StatementFieldMatch[]; edits: Record<string, FieldEdit>; update: (changes: Record<string, FieldEdit>) => void;
  profile: StatementProfile; reporting: ReportingTime;
}) {
  const groupId = useId();
  const [draft, setDraft] = useState("");
  const { field, original } = matches[0];
  const label = statementFieldLabels[field];
  const pages = new Set(matches.flatMap((match) => match.page === undefined ? [] : [match.page]));
  const approved = matches.filter(({ id }) => edits[id]?.approved).length;
  const multiline = ["holder", "street", "branchAddress"].includes(field);
  return <details className="statement-field-group">
    <summary><span><strong>{label}</strong><span className="statement-field-original">{original}</span></span>
      <small>{matches.length} {matches.length === 1 ? "occurrence" : "occurrences"}{pages.size > 0 && ` · ${pages.size} ${pages.size === 1 ? "page" : "pages"}`}{approved > 0 && ` · ${approved} approved`}</small></summary>
    <div className="statement-field-group-body">
      {matches.length > 1 && <div className="statement-field-batch">
        <label className="mock-field" htmlFor={groupId}><span>Replacement for all {matches.length} matches</span>
          <textarea id={groupId} value={draft} rows={2} maxLength={300} onChange={(event) => setDraft(event.currentTarget.value)} /></label>
        <button type="button" className="secondary-button" disabled={!draft.trim()} onClick={() =>
          update(Object.fromEntries(matches.map(({ id }) => [id, { approved: true, value: draft }])))}>Approve all {matches.length}</button>
        <button type="button" className="secondary-button" onClick={() =>
          update(Object.fromEntries(matches.map(({ id }) => [id, { ...edits[id], approved: false }])))}>Skip group</button>
      </div>}
      <div className="statement-field-matches">
        {matches.map((match, index) => {
          const selected = edits[match.id];
          const value = selected?.value ?? fieldReplacement(match, profile, reporting);
          const inputLabel = `Replacement for ${label.toLowerCase()} occurrence ${index + 1}`;
          const change = (value: string) => update({ [match.id]: { approved: selected?.approved ?? false, value } });
          return <div key={match.id} className="statement-field-match">
            <label className="statement-check"><input type="checkbox" aria-label={`Approve ${label.toLowerCase()} occurrence ${index + 1}`}
              checked={selected?.approved ?? false} onChange={(event) => update({ [match.id]: { ...selected, approved: event.currentTarget.checked } })} /> Approve</label>
            <div><strong className="statement-field-original">{match.original}</strong><small>{match.location}
              {match.page && !match.location.includes("PDF page") ? ` · Page ${match.page} (explicit break)` : ""}
              {match.inferred ? " · Suggested match" : ""}{match.ocrConfidence !== undefined
                ? ` · OCR${match.ocrConfidence < 75 ? " (low confidence)" : ""}` : ""}</small></div>
            <label className="mock-field"><span>Replacement</span>{multiline
              ? <textarea aria-label={inputLabel} value={value} maxLength={300} rows={Math.min(4, Math.max(2, value.split("\n").length))} onChange={(event) => change(event.currentTarget.value)} />
              : <input aria-label={inputLabel} value={value} maxLength={300} onChange={(event) => change(event.currentTarget.value)} />}</label>
          </div>;
        })}
      </div>
    </div>
  </details>;
}

export function StatementFieldReview({ fields, edits, onEdits, profile, reporting, onFind }: {
  fields: StatementFieldMatch[]; edits: Record<string, FieldEdit>; onEdits: (edits: Record<string, FieldEdit>) => void;
  profile: StatementProfile; reporting: ReportingTime; onFind: (query: string, replacement: string) => number;
}) {
  const [findMessage, setFindMessage] = useState("");
  const review = fields.filter((field) => !["opening", "closing", "debit", "credit", "salary"].includes(field.field));
  const groups = Array.from(Map.groupBy(review, ({ field, original }) => `${field}:${original.toLocaleLowerCase().replace(/\s+/g, " ")}`).values());
  const profileHolderMatches = new Set(holderMatchesForProfile(review).map(({ id }) => id));
  const approved = review.filter((field) => edits[field.id]?.approved).length;
  return <article className="panel mock-table statement-field-review" aria-label="Review detected statement fields">
    <div className="mock-table-heading"><div><h2>Review detected statement fields</h2><p>Open a field to see every occurrence. Edit its value, then approve the matches you want to change. Shared Word headers and footers update wherever they appear.</p></div>
      {review.length > 0 && <span role="status">{approved} of {review.length} approved</span>}
    </div>
    {review.length > 0 ? <>
      <div className="statement-field-actions">
        <button type="button" className="secondary-button" onClick={() => onEdits({ ...edits, ...Object.fromEntries(review.filter((field) =>
          (!field.inferred || profileHolderMatches.has(field.id)) && Boolean(profileFieldValue(field.field, profile, reporting)))
          .map((field) => [field.id, { approved: true }])) })}>Apply profile to detected fields</button>
        <button type="button" className="secondary-button" onClick={() => onEdits(Object.fromEntries(Object.entries(edits).map(([id, edit]) => [id, { ...edit, approved: false }])))}>Skip all fields</button>
      </div>
      <div className="statement-field-groups">
        {groups.map((matches) => <FieldGroup key={matches[0].id} matches={matches} edits={edits} profile={profile} reporting={reporting}
          update={(changes) => onEdits({ ...edits, ...changes })} />)}
      </div>
    </> : <p>No recognizable account or reporting fields were found. Try finding the text manually.</p>}
    <details className="statement-field-find">
      <summary>Manual Find &amp; Replace</summary>
      <p>Search for the exact words or number as printed. Matches outside transaction rows are added for review; nothing changes until approved.</p>
      <form onSubmit={(event) => {
        event.preventDefault();
        const data = new FormData(event.currentTarget);
        const count = onFind(String(data.get("find") ?? ""), String(data.get("replacement") ?? ""));
        setFindMessage(count ? `Added ${count} ${count === 1 ? "match" : "matches"} for review under Manual match.`
          : "No new matches. Check the spelling, or look for the value in the groups above.");
      }}>
        <label className="mock-field"><span>Text to find</span><textarea name="find" rows={2} minLength={2} maxLength={300} required /></label>
        <label className="mock-field"><span>Replacement (optional)</span><input name="replacement" maxLength={300} /></label>
        <button type="submit" className="secondary-button">Find occurrences</button>
      </form>
      {findMessage && <p role="status">{findMessage}</p>}
    </details>
  </article>;
}
