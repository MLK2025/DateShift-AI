import type { PDFDocumentProxy } from "pdfjs-dist";
import { findDates, shiftDateLabel } from "./date-shifts";
import { openPdf } from "./document-text";
import type { DocumentChange } from "./document-export";
import { reconcileLedger } from "./ledger";
import { cellText, indexLedgerXml, setLedgerCellText, writeLedgerAmounts } from "./ledger-docx";
import { addSampleFooter } from "./sample-docx-footer";
import { statementMonthShift, type ReportingTime, type StatementProfile, type StatementSettings, type StatementSnapshot } from "./sample-statement";
import { approvedFieldReplacements, fieldSegments, parseStatementEntry, planStatementTextLines, uploadedProfile, type FieldEdit, type FieldSegment, type StatementField } from "./statement-fields";
import { applyStatementWordChanges } from "./statement-word-edits";
import { sourceMoneyLabel, wordStatementBody, wordStatementParts, type PdfCell, type UploadedStatement } from "./uploaded-statement-source";
import { indexWordText, openWordDocument } from "./word-text";
import { writeUploadedPdf, type PdfStatementChange } from "./uploaded-statement-pdf";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const docxMime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
type Shift = Pick<StatementSettings, "shiftMonths" | "preserveMonthEnd">;
type PlannedChange = DocumentChange & { part: string; collapse?: boolean; metadata?: boolean; group?: NonNullable<PdfStatementChange["group"]> };
type StatementExportPlan = { source: UploadedStatement; snapshot: StatementSnapshot | null; changes: PlannedChange[]; shift: Shift; currency: string };

export function planUploadedStatement(
  source: UploadedStatement, edits: Record<string, FieldEdit>, inputProfile: StatementProfile, inputReporting: ReportingTime,
  shift: Shift, snapshot: StatementSnapshot | null,
): StatementExportPlan {
  const months = statementMonthShift(shift);
  const { profile, reporting } = uploadedProfile(inputProfile, inputReporting, shift, snapshot);
  let currency = source.ledger?.currency || source.fields.find((field) => field.field === "currency")?.original.toUpperCase() || "GHS";
  const changes: PlannedChange[] = [];
  const occupied = new Map<string, FieldSegment[]>();
  const overlaps = (part: string, start: number, length: number) => occupied.get(part)?.some((piece) =>
    start < piece.start + piece.original.length && piece.start < start + length);
  const addMetadata = (part: string, segments: FieldSegment[], value: string, field: StatementField) => {
    const lines = planStatementTextLines(segments, value);
    segments.forEach((piece, index) => {
      if (overlaps(part, piece.start, piece.original.length)) throw new Error("Two approved fields overlap. Skip one of those matches before exporting.");
      const used = occupied.get(part) ?? [];
      used.push(piece);
      occupied.set(part, used);
      changes.push({ part, ...lines[index],
        group: source.kind === "pdf" && (segments.length > 1 || /\r?\n/.test(value) || ["holder", "street", "branchAddress"].includes(field))
          ? { value, index, key: `${part}:${segments[0].start}`, suffix: piece.suffix } : undefined });
    });
  };
  for (const { field, value, segments } of approvedFieldReplacements({ fields: source.fields, edits }, profile, reporting)) {
    if (field.field === "currency") currency = value.toUpperCase();
    addMetadata(field.part, segments, value, field.field);
  }
  const summary = snapshot && { opening: snapshot.opening, closing: snapshot.closing,
    debit: snapshot.debitTotal, credit: snapshot.creditTotal, salary: snapshot.salary.paid };
  for (const field of source.fields) {
    if (!summary || !Object.hasOwn(summary, field.field) || edits[field.id]?.approved) continue;
    const updated = sourceMoneyLabel(summary[field.field as keyof typeof summary], field.original, currency, false);
    if (updated !== field.original) changes.push({ part: field.part, original: field.original, sourceIndex: field.start, updated, selected: true,
      metadata: source.kind === "pdf" && (field.field === "debit" || field.field === "credit") });
  }
  if (months) {
    const metadataByPart = Map.groupBy(source.fields.flatMap(fieldSegments), ({ block }) => block.part);
    for (const block of source.blocks) {
      // The ledger writer owns posting/value dates. Reporting fields remain
      // individually reviewable even when other dates are shifted.
      if (snapshot && (source.kind === "pdf" ? source.pdf?.slots.some((row) => Object.values(row).some((cell) => cell.start === block.start)) : block.part === wordStatementBody && block.row)) continue;
      const known = metadataByPart.get(block.part) ?? [];
      for (const date of findDates(block.text, { months: Math.abs(months), direction: months < 0 ? "backward" : "forward",
        amount: months, excludeTerms: [], includeTerms: [], preserveMonthEnd: shift.preserveMonthEnd, summary: "" }).dates) {
        const sourceIndex = date.sourceIndex + block.start;
        if (!date.selected || overlaps(block.part, sourceIndex, date.original.length)
          || known.some((field) => sourceIndex < field.start + field.original.length && sourceIndex + date.original.length > field.start)) continue;
        changes.push({ ...date, part: block.part, sourceIndex, kind: "date" });
      }
    }
  }
  return { source, snapshot, changes, shift, currency };
}

function rowDate(original: string, date: string, time: string) {
  const source = parseStatementEntry(original);
  if (source?.date === date && source.time === time) return original;
  const label = source?.style.format(new Date(`${date}T00:00:00Z`)) ?? date;
  return [label, time, time ? source?.zone : ""].filter(Boolean).join(" ");
}

function revisedClock(original: string, time: string) {
  if (!time) return "";
  const source = original.match(/(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?/);
  return source ? original.replace(source[0], time) : time;
}

function updateDateCell(cell: Element, label: string, date: string, time: string) {
  setLedgerCellText(cell, label);
  for (const control of Array.from(cell.getElementsByTagNameNS(word, "date"))) {
    if (control.hasAttributeNS(word, "fullDate")) {
      control.setAttributeNS(word, "w:fullDate", `${date}T${time.length === 5 ? time + ":00" : time || "00:00:00"}Z`);
    }
  }
}

async function exportWord(plan: StatementExportPlan) {
  const { source, snapshot } = plan;
  const { zip, xml } = await openWordDocument(source.file);
  const ledger = snapshot ? indexLedgerXml(xml) : null;
  let mainDocument: Document | undefined;
  const serializer = new XMLSerializer();
  const months = statementMonthShift(plan.shift);
  for (const { part, xml: xmlPart } of await wordStatementParts(zip)) {
    if (!xmlPart) continue;
    const changes = plan.changes.filter((change) => change.part === part);
    const indexed = indexWordText(part === wordStatementBody && ledger ? ledger.document : xmlPart);
    applyStatementWordChanges(indexed, changes);
    if (part === wordStatementBody) mainDocument = indexed.document;
    else if (changes.length) zip.file(part, serializer.serializeToString(indexed.document));
  }
  if (!mainDocument) throw new Error("The Word document body could not be read.");
  if (snapshot && ledger) {
    const originals = ledger.cashRows.map((cells) => cells.valueDate ? cellText(cells.valueDate) : "");
    for (const [index, cells] of ledger.cashRows.entries()) {
      const row = snapshot.rows[index];
      const time = row.time;
      updateDateCell(cells.date, rowDate(cellText(cells.date), row.date, cells.time ? "" : time), row.date, time);
      if (cells.time) setLedgerCellText(cells.time, revisedClock(cellText(cells.time), time));
      if (cells.description) setLedgerCellText(cells.description, row.description);
      if (cells.reference) setLedgerCellText(cells.reference, row.reference);
      if (cells.valueDate) {
        const original = originals[Number(row.id.slice("uploaded-".length))];
        const valueDate = original && months ? shiftDateLabel(original, months, plan.shift.preserveMonthEnd) : original;
        setLedgerCellText(cells.valueDate, valueDate || rowDate(cellText(cells.valueDate), row.date, ""));
      }
    }
    writeLedgerAmounts(mainDocument, ledger.cashRows, ledger.summaries, { ...snapshot, transactions: snapshot.rows }, false, plan.currency);
    const exported = indexLedgerXml(serializer.serializeToString(mainDocument)).ledger;
    const totals = reconcileLedger(exported);
    if (totals.closing !== snapshot.closing || totals.mismatches || totals.debit !== snapshot.debitTotal || totals.credit !== snapshot.creditTotal) {
      throw new Error("The Word table could not retain the approved balances. Review the source transaction cells.");
    }
  }
  await addSampleFooter(zip, mainDocument);
  zip.file(wordStatementBody, serializer.serializeToString(mainDocument));
  return zip.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: docxMime });
}

function pdfChanges(plan: StatementExportPlan) {
  const changes: PdfStatementChange[] = plan.changes.map((value) => ({
    start: value.sourceIndex, original: value.original, updated: value.updated, group: value.group, metadata: value.metadata,
  }));
  const { snapshot, source, currency } = plan;
  if (!snapshot || !source.pdf) return changes;
  const pdf = source.pdf;
  const add = (slot: PdfCell | undefined, updated: string, right = false) => {
    if (slot && updated !== slot.text) changes.push({ slot, start: slot.start, original: slot.text, updated, right });
  };
  const months = statementMonthShift(plan.shift);
  for (const [index, slots] of pdf.slots.entries()) {
    const row = snapshot.rows[index];
    add(slots.date, rowDate(slots.date!.text, row.date, slots.time ? "" : row.time));
    add(slots.time, revisedClock(slots.time?.text ?? "", row.time));
    add(slots.description, row.description);
    add(slots.reference, row.reference);
    const valueDate = pdf.slots[Number(row.id.slice("uploaded-".length))]?.valueDate?.text;
    if (valueDate) add(slots.valueDate, months ? shiftDateLabel(valueDate, months, plan.shift.preserveMonthEnd) : valueDate);
    for (const field of ["debit", "credit", "balance"] as const) {
      if (slots[field]) add(slots[field], sourceMoneyLabel(row[field], slots[field]!.text, currency, field !== "balance"), true);
    }
  }
  return changes;
}

export async function exportUploadedStatement(plan: StatementExportPlan, pdf?: PDFDocumentProxy, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const { source } = plan;
  const fileName = `${source.file.name.replace(/(?:-SAMPLE)?\.(docx|pdf)$/i, "")}-SAMPLE.${source.kind}`;
  if (source.kind === "docx") return { blob: await exportWord(plan), fileName };
  const task = pdf ? null : await openPdf(source.file);
  try {
    const document = pdf ?? await task!.promise;
    signal?.throwIfAborted();
    return { blob: await writeUploadedPdf(source.file, document, source.pdf!.extraction, pdfChanges(plan), signal), fileName };
  } finally {
    await task?.destroy();
  }
}
