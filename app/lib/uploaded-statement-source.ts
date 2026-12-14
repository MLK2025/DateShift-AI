import type JSZip from "jszip";
import { extractDocument, type DocumentExtraction, type PdfTextSpan } from "./document-text";
import { formatMoney, parseMoney, type LedgerTransaction } from "./ledger";
import { cellText, headerColumns, indexLedgerXml } from "./ledger-docx";
import { detectStatementFields, parseStatementEntry, type StatementFieldMatch, type TextBlock } from "./statement-fields";
import type { StatementRow } from "./sample-statement";
import { indexWordText, openWordDocument } from "./word-text";

const main = "word/document.xml";
const zero = BigInt(0);
const timeInCell = /\b(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?\b/;
export const wordStatementBody = main;
export const pdfStatementPart = "pdf";

export type PdfCell = TextBlock & {
  page: number; x: number; right: number; y: number; height: number; rotation: number;
  leftLimit?: number; rightLimit?: number;
};
export type PdfRowSlots = Partial<Record<"date" | "time" | "debit" | "credit" | "balance" | "description" | "reference" | "valueDate", PdfCell>>;
export type UploadedStatement = {
  kind: "docx" | "pdf"; file: File; blocks: TextBlock[]; fields: StatementFieldMatch[];
  ledger: { rows: StatementRow[]; currency: string; opening: bigint } | null;
  ledgerMessage: string;
  pdf?: { extraction: DocumentExtraction; slots: PdfRowSlots[] };
};

export async function wordStatementParts(zip: JSZip) {
  const paths = new Set([main, ...zip.file(/^word\/(?:header|footer)[^/]*\.xml$/i).map((entry) => entry.name)]);
  const relationships = await zip.file("word/_rels/document.xml.rels")?.async("string");
  if (relationships) {
    const doc = new DOMParser().parseFromString(relationships, "application/xml");
    for (const rel of Array.from(doc.getElementsByTagNameNS("*", "Relationship"))) {
      const target = rel.getAttribute("Target");
      if (target && /\/(?:header|footer)$/.test(rel.getAttribute("Type") ?? "") && rel.getAttribute("TargetMode") !== "External") {
        const resolved = new URL(target, "https://word.invalid/word/document.xml");
        if (resolved.origin === "https://word.invalid" && resolved.pathname.startsWith("/word/")) paths.add(resolved.pathname.slice(1));
      }
    }
  }
  return Promise.all(Array.from(paths, async (part) => ({ part, xml: await zip.file(part)?.async("string") })));
}

function ancestor(element: Element | null, name: string) {
  for (let node = element; node; node = node.parentElement) if (node.localName === name) return node;
  return null;
}

function wordBlocks(part: string, xml: string) {
  const { paragraphs, text } = indexWordText(xml);
  const rows = new Map<Element, string>();
  const location = part === main ? "Document body" : `Word ${part.replace(/^.*\//, "").replace(/\.xml$/i, "")}`;
  return paragraphs.map((group): TextBlock => {
    const cell = ancestor(group.nodes[0]?.parentElement ?? null, "tc");
    const row = cell?.parentElement;
    if (row && !rows.has(row)) rows.set(row, `${part}:row${rows.size}`);
    return {
      part, start: group.start, text: text.slice(group.start, group.end),
      location: row ? `${location} · table row ${Number(rows.get(row)?.split("row").at(-1)) + 1}` : location,
      row: row ? rows.get(row) : undefined,
      column: row ? Array.from(row.children).filter((child) => child.localName === "tc").indexOf(cell!) : undefined,
    };
  });
}

export function sourceTransaction(row: LedgerTransaction, index: number, reference = "", time = ""): StatementRow {
  const entry = parseStatementEntry(row.date);
  if (!entry) throw new Error(`Transaction ${index + 1} has a date that could not be identified. Account fields can still be edited.`);
  if (row.debit > zero && row.credit > zero) throw new Error("A source row includes both a debit and a credit. Account fields can still be edited.");
  const payroll = row.credit > zero && /\b(?:payroll|salar(?:y|ies)|staff\s+pay|stff\b.*\bsal|wages?)\b/i.test(row.description);
  const flow = row.debit > zero ? "debit" : "credit";
  return {
    id: `uploaded-${index}`, date: entry.date, time: time.match(timeInCell)?.[0] || entry.time, reference,
    description: row.description, category: payroll ? "Payroll" : flow === "credit" ? "Credit" : "Debit",
    flow, payroll, amount: row.debit + row.credit, locked: false,
  };
}

export function indexPdfStatement(source: DocumentExtraction) {
  const lines: PdfCell[][] = [];
  const spanIndex: PdfTextSpan[] = [];
  let text = "";
  const pages = Map.groupBy(source.pdfSpans, (span) => span.pageNumber);
  for (const [page, spans] of pages) {
    const rows: PdfTextSpan[][] = [];
    const horizontal = spans.filter((span) => Math.abs(span.rotation) <= 1 && span.text.trim());
    for (const span of horizontal.sort((a, b) => b.y - a.y || a.x - b.x)) {
      const last = rows.at(-1);
      if (last && Math.abs(last[0].y - span.y) <= Math.min(3, span.height * .31)) last.push(span);
      else rows.push([span]);
    }
    // Keep rotated and decorative text in the index so untouched fragments
    // retain a searchable text layer on a changed page.
    for (const span of spans.filter((span) => Math.abs(span.rotation) > 1 && span.text.trim())) rows.push([span]);
    for (const [index, row] of rows.entries()) {
      const line: PdfCell[] = [];
      for (const span of row.sort((a, b) => a.x - b.x)) {
        const last = line.at(-1);
        const gap = last ? span.x - last.right : Infinity;
        const join = last && gap <= Math.max(5, span.height * .65);
        text += join ? (/\s$/.test(last.text) || /^\s/.test(span.text) || gap < .8 ? "" : " ") : "\n";
        const start = text.length;
        const value = span.text.replace(/\u00a0/g, " ");
        text += value;
        spanIndex.push({ ...span, start, end: text.length, text: value });
        if (join) {
          last.text = text.slice(last.start);
          last.right = Math.max(last.right, span.x + span.width);
        } else {
          line.push({ part: pdfStatementPart, start, text: value, location: `PDF page ${page}`, row: `${page}:${index}`,
            column: line.length, page, x: span.x, y: span.y, height: span.height, right: span.x + span.width, rotation: span.rotation });
        }
      }
      lines.push(line);
    }
  }
  return { lines, extraction: { ...source, text, pdfSpans: spanIndex } };
}

function findPdfRows(lines: PdfCell[][], fields: StatementFieldMatch[]) {
  const rows: StatementRow[] = [];
  const slots: PdfRowSlots[] = [];
  const currency = fields.find((field) => field.field === "currency")?.original.toUpperCase() ?? "";
  const explicitOpening = parseMoney(fields.find((field) => field.field === "opening")?.original ?? "", currency);
  let firstBalance: { row: StatementRow; opening: bigint } | null = null;
  let columns: ReturnType<typeof headerColumns> = null;
  let anchors: PdfCell[] = [];
  for (const line of lines) {
    const head = headerColumns(line.map((cell) => cell.text.trim()));
    if (head) { anchors = line; columns = head; continue; }
    if (!columns || !line.length || Math.abs(line[0].rotation) > 1) continue;
    const boundaries = anchors.slice(1).map((cell, index) => (anchors[index].right + cell.x) / 2);
    const byColumn = new Map<number, PdfCell>();
    for (const cell of line) {
      const found = boundaries.findIndex((boundary) => (cell.x + cell.right) / 2 < boundary);
      const column = found < 0 ? anchors.length - 1 : found;
      const prior = byColumn.get(column);
      if (prior) {
        // Two independently spaced strings in one slot cannot be rewritten as
        // one reliably positioned value.
        byColumn.delete(column);
      } else byColumn.set(column, cell);
    }
    const date = byColumn.get(columns.date);
    const dateValue = date && parseStatementEntry(date.text);
    const cash = (column: number) => {
      const value = byColumn.get(column)?.text.trim() ?? "";
      return /^[—–-]?$/.test(value) ? zero : parseMoney(value, currency);
    };
    const balance = cash(columns.balance);
    if (!date || !dateValue) continue;
    if (!byColumn.has(columns.balance) || balance === null) {
      if (byColumn.has(columns.debit) || byColumn.has(columns.credit)) throw new Error("A PDF transaction balance could not be identified. Account fields can still be edited.");
      continue;
    }
    const debit = cash(columns.debit), credit = cash(columns.credit);
    if (debit === null || credit === null) throw new Error("One PDF transaction amount could not be read. Account fields can still be edited.");
    const outflow = (debit < zero ? -debit : debit) + (credit < zero ? -credit : zero);
    const inflow = credit > zero ? credit : zero;
    const time = byColumn.get(columns.time)?.text.trim();
    const description = byColumn.get(columns.description)?.text.trim() ?? "";
    const reference = byColumn.get(columns.reference)?.text.trim() ?? "";
    const row = sourceTransaction({ date: date.text, description, debit: outflow, credit: inflow, balance }, rows.length, reference, time);
    if (!firstBalance || `${row.date}T${row.time}` < `${firstBalance.row.date}T${firstBalance.row.time}`) {
      firstBalance = { row, opening: balance - inflow + outflow };
    }
    rows.push(row);
    slots.push(Object.fromEntries((["date", "time", "description", "reference", "valueDate", "debit", "credit", "balance"] as const).flatMap((key) => {
      const column = columns![key];
      if (column < 0) return [];
      const cell = byColumn.get(column);
      // An empty slot is still writable when a reviewed row changes direction.
      const mark = anchors[column];
      const leftLimit = boundaries[column - 1];
      const rightLimit = (byColumn.get(column + 1)?.x ?? anchors[column + 1]?.x ?? (cell?.right ?? mark.right) + 10) - 5;
      return [[key, { ...(cell ?? { ...mark, page: date.page, y: date.y, start: -1, text: "",
        right: Math.max(mark.right, mark.x + mark.height * 3) }), leftLimit, rightLimit }]];
    })));
  }
  if (!firstBalance) throw new Error("The PDF transaction columns could not be identified. You can still edit the detected statement fields.");
  return { rows, currency, opening: explicitOpening ?? firstBalance.opening, slots };
}

export async function inspectUploadedStatement(file: File, extracted?: DocumentExtraction): Promise<UploadedStatement> {
  if (/\.docx$/i.test(file.name)) {
    const { zip, xml } = await openWordDocument(file);
    const blocks = (await wordStatementParts(zip)).flatMap(({ part, xml }) => xml ? wordBlocks(part, xml) : []);
    const fields = detectStatementFields(blocks);
    try {
      const { ledger, cashRows, summaries } = indexLedgerXml(xml);
      const rows = ledger.transactions.map((row, index) => sourceTransaction(row, index,
        cashRows[index].reference ? cellText(cashRows[index].reference!) : "",
        cashRows[index].time ? cellText(cashRows[index].time!) : ""));
      const first = rows.reduce((oldest, row, index) =>
        `${row.date}T${row.time}` < `${rows[oldest].date}T${rows[oldest].time}` ? index : oldest, 0);
      const earliest = ledger.transactions[first];
      const opening = !summaries.opening.length && earliest.balance !== null ? earliest.balance - earliest.credit + earliest.debit : ledger.opening;
      return { kind: "docx", file, blocks, fields, ledger: { rows, currency: ledger.currency, opening }, ledgerMessage: "" };
    } catch (error) {
      return { kind: "docx", file, blocks, fields, ledger: null, ledgerMessage: error instanceof Error ? error.message : "" };
    }
  }
  const { lines, extraction } = indexPdfStatement(extracted ?? await extractDocument(file));
  const blocks = lines.flat();
  if (!blocks.length) throw new Error("This PDF has no selectable text. Run OCR before editing its statement fields.");
  const fields = detectStatementFields(blocks);
  try {
    const { slots, ...ledger } = findPdfRows(lines, fields);
    return { kind: "pdf", file, blocks, fields, ledger, ledgerMessage: "", pdf: { extraction, slots } };
  } catch (error) {
    return { kind: "pdf", file, blocks, fields, ledger: null, ledgerMessage: error instanceof Error ? error.message : "", pdf: { extraction, slots: [] } };
  }
}

export function sourceMoneyLabel(value: bigint, original: string, currency: string, blankZero = true) {
  if (value === zero && blankZero && /^[—–-]?\s*$/.test(original)) return original;
  if (value === parseMoney(original, currency) && !/^[-−]/.test(original)) return original;
  const prefix = original.trim().match(/^([₵$€£]|[A-Z]{3})\s*(?=[\d(])/i)?.[1];
  return `${prefix && parseMoney(`${prefix} 0`, currency) !== null ? `${prefix} ` : ""}${formatMoney(value)}`;
}
