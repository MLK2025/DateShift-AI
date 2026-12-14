"use client";

import { fieldReplacement, profileFieldValue, statementFieldLabels, type FieldEdit, type StatementFieldMatch } from "./lib/statement-fields";
import type { ReportingTime, StatementProfile } from "./lib/sample-statement";

export function StatementFieldReview({ fields, edits, onEdits, profile, reporting }: {
  fields: StatementFieldMatch[]; edits: Record<string, FieldEdit>; onEdits: (edits: Record<string, FieldEdit>) => void;
  profile: StatementProfile; reporting: ReportingTime;
}) {
  const review = fields.filter((field) => !["opening", "closing", "debit", "credit", "salary"].includes(field.field));
  const approved = review.filter((field) => edits[field.id]?.approved).length;
  return <article className="panel mock-table">
    <div className="mock-table-heading"><div><h2>Review detected statement fields</h2><p>Approve each occurrence to update it. Edit a replacement to override the account profile for that occurrence.</p></div>
      {review.length > 0 && <span>{approved} of {review.length} approved</span>}
    </div>
    {review.length ? <>
      <div className="statement-field-actions">
        <button type="button" className="secondary-button" onClick={() => onEdits(Object.fromEntries(review.map((field) => [field.id, {
          approved: !field.inferred && Boolean(profileFieldValue(field.field, profile, reporting)),
        }])))}>Apply profile to detected fields</button>
        <button type="button" className="secondary-button" onClick={() => onEdits(Object.fromEntries(Object.entries(edits).map(([id, edit]) => [id, { ...edit, approved: false }])))}>Skip all fields</button>
      </div>
      <div className="statement-field-matches">
        {review.map((field, index) => {
          const selected = edits[field.id];
          const label = statementFieldLabels[field.field];
          const value = selected?.value ?? fieldReplacement(field, profile, reporting);
          const approval = `Approve ${label.toLowerCase()} occurrence ${index + 1}`;
          return <div key={field.id} className="statement-field-match">
            <label className="statement-check"><input type="checkbox" aria-label={approval} checked={selected?.approved ?? false}
              onChange={(event) => onEdits({ ...edits, [field.id]: { ...selected, approved: event.currentTarget.checked } })} />{label}</label>
            <div><strong>{field.original}</strong><small>{field.location}{field.inferred ? " · Suggested match" : ""}</small></div>
            <label className="mock-field"><span>Replacement</span><input aria-label={`Replacement for ${label.toLowerCase()} occurrence ${index + 1}`}
              value={value} maxLength={180} onChange={(event) => onEdits({ ...edits, [field.id]: { approved: true, value: event.currentTarget.value } })} /></label>
          </div>;
        })}
      </div>
    </> : <p>No recognizable account or reporting fields were found in the document’s selectable text.</p>}
  </article>;
}
