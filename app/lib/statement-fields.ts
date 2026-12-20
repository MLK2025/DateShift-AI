import { parseMoney, transactionSummaryDirection } from "./ledger";
import { templateDate } from "./mock-ledger";
import { resolveReportingTime, shiftStatementDate, statementMonthShift, statementTime, type ReportingTime, type StatementProfile, type StatementSettings, type StatementSnapshot } from "./sample-statement";

export const statementFieldLabels = {
  holder: "Account holder", branch: "Branch", accountNumber: "Account number", customerNumber: "Customer number", accountType: "Account type",
  reporting: "Reporting time", reportingDate: "Reporting date", reportingClock: "Reporting clock", timezone: "Reporting timezone",
  bank: "Bank name", street: "Customer address", branchAddress: "Branch address", area: "Area or suburb", digitalAddress: "Digital address",
  phone: "Phone", email: "Email", manual: "Manual match",
  city: "City", region: "Region", currency: "Currency", symbol: "Currency symbol", period: "Statement period",
  periodStart: "Statement start", periodEnd: "Statement end", opening: "Opening balance", closing: "Closing balance",
  debit: "Total debits", credit: "Total credits", salary: "Salary paid",
} as const;

export type StatementField = keyof typeof statementFieldLabels;
export type TextBlock = {
  part: string; location: string; start: number; text: string; row?: string; column?: number; table?: number;
  page?: number; pageHeight?: number; x?: number; y?: number; right?: number; height?: number; bold?: boolean;
  ocrConfidence?: number; transaction?: boolean;
};
export type FieldSegment = { start: number; original: string; block: TextBlock; suffix?: string };
export type StatementFieldMatch = {
  id: string; field: StatementField; original: string; start: number; part: string; location: string; inferred?: boolean; ocrConfidence?: number;
  segments?: FieldSegment[]; page?: number;
  addressHeading?: boolean;
};
export type FieldEdit = { approved: boolean; value?: string };
export type StatementFieldReviewState = { fields: StatementFieldMatch[]; edits: Record<string, FieldEdit> };

const labels: Record<StatementField, string[]> = {
  holder: ["account holder name", "account holder", "customer name", "name of the account", "name of account", "account name", "business name"],
  branch: ["bank branch", "branch name", "branch"],
  accountNumber: ["account number", "account no", "acct number", "acct no", "a/c number", "a/c no", "account #"],
  customerNumber: ["customer number", "customer no", "customer id", "customer #"],
  accountType: ["account type or product", "account type", "account class", "product name", "product", "account product"],
  reporting: ["reporting time", "report time", "generated on", "generated at", "date generated", "printed on", "statement generated", "report timestamp", "date"],
  reportingDate: ["reporting date", "statement generation date", "report date"],
  reportingClock: ["reporting clock", "time generated", "report clock"],
  timezone: ["reporting timezone", "time zone", "timezone"],
  bank: ["bank name", "bank"],
  street: ["postal address", "street address", "address", "street"],
  branchAddress: ["bank branch address", "branch address"],
  phone: ["telephone number", "phone number", "mobile number", "telephone", "phone", "mobile", "m"],
  email: ["email address", "e-mail address", "email", "e-mail", "e"],
  manual: [],
  area: ["area or suburb", "suburb", "area"],
  digitalAddress: ["digital address", "ghana post gps"],
  city: ["city"], region: ["region"], currency: ["currency code", "currency"], symbol: ["currency symbol"],
  period: ["statement period", "period"], periodStart: ["statement start date", "statement start", "period start", "statement from", "period from"],
  periodEnd: ["statement end date", "statement end", "period end", "statement to", "period to"],
  opening: ["opening balance", "balance brought forward"], closing: ["closing balance", "ending balance", "balance carried forward"],
  debit: ["total debits", "total debit", "total withdrawals"], credit: ["total credits", "total credit", "total deposits"],
  salary: ["salary paid", "total payroll"],
};

const labelKey = (text: string) => text.toLowerCase().replace(/[\s_.:–—-]+/g, "");
const aliasMap = new Map(Object.entries(labels).flatMap(([field, aliases]) => aliases.map((alias) => [labelKey(alias), field as StatementField] as const)));
const labelPattern = Object.values(labels).flat().sort((a, b) => b.length - a.length)
  .map((label) => label.split(" ").join("[\\s_.-]+")).join("|");
const labelsInText = new RegExp(`(^|[\\s|;])(${labelPattern})(?![\\p{L}\\p{N}])([.\\s]*[:=：–—][\\s]*|[.\\s]+|$)`, "giu");
const product = /^(?:standard savings|pure save|current account(?: individuals[_ ]lcy)?|student account|[a-z ]+ savings(?: account)?)$/i;
const clockPattern = /\b(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?\b/;
const zonePattern = /\b(?:GMT|UTC)(?:[+-]\d{2}:?\d{2})?\b|\b[A-Za-z_]+\/[A-Za-z_]+\b/i;
const dateInText = /\b(?:\d{4}[-/.][a-z\d]{1,9}[-/.]\d{1,2}|\d{1,2}[-/. ][a-z\d]{1,9}[-/. ]\d{4})\b/i;
const namedTimestamp = /\b([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(?:(?:\S+\s+){0,3})?(\d{4})\b/i;

export function parseStatementEntry(text: string) {
  const clean = text.trim().replace(/(?<=[\da-z])\s+([-/.])\s*(?=[\da-z])/gi, "$1")
    .replace(/(?<=[\da-z])([-/.])\s+(?=[\da-z])/gi, "$1");
  const date = templateDate(clean) ?? templateDate(clean.match(dateInText)?.[0] ?? "") ?? (() => {
    const named = clean.match(namedTimestamp);
    return named ? templateDate(`${named[2]}-${named[1]}-${named[3]}`) : null;
  })();
  if (!date) return null;
  const time = clean.match(clockPattern)?.[0] ?? "";
  return { date: date.date.toISOString().slice(0, 10), time, style: date, zone: time ? clean.match(zonePattern)?.[0] ?? "" : "" };
}

export function parseReportTime(text: string): ReportingTime | null {
  const entry = parseStatementEntry(text);
  if (!entry || !entry.time) return null;
  const zone = entry.zone || "GMT";
  const offset = zone.match(/^(?:GMT|UTC)([+-]\d{2}):?(\d{2})$/i);
  return { date: entry.date, time: entry.time, timezone: offset ? `${offset[1]}:${offset[2]}` : zone };
}

function validValue(field: StatementField, raw: string) {
  const value = raw.trim();
  if (!value || value.length > 300 || /^sample$/i.test(value) || aliasMap.has(labelKey(value))) return false;
  if (field === "accountNumber" || field === "customerNumber") return /\d/.test(value) && /^[\p{L}\p{N} /._-]{4,45}$/u.test(value) && !dateInText.test(value);
  if (field === "email") return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
  if (field === "phone") return /^\+?[\d ()-]{8,21}$/.test(value);
  if (field === "reporting") return Boolean(parseStatementEntry(value) || statementTime(value));
  if (field === "reportingClock") return Boolean(statementTime(value));
  if (field === "timezone") return zonePattern.test(value);
  if (["periodStart", "periodEnd", "reportingDate"].includes(field)) return Boolean(parseStatementEntry(value));
  if (field === "period") return /\d.{4,}(?:\s[-–—]\s|\bto\b).+\d/i.test(value);
  if (["opening", "closing", "debit", "credit", "salary"].includes(field)) return parseMoney(value) !== null;
  if (field === "currency") return /^[A-Z]{3}$/i.test(value);
  if (field === "symbol") return value.length <= 8;
  return /\p{L}/u.test(value) && !/^\d+[:./-]\d|^(?:opening|closing|transaction)\s/i.test(value);
}

const addressStart = /\b(?:P\s*\.?\s*O\s*\.?\s*BOX|[A-Z]{2}-\d{3}-\d{3,5}|STREET|ROAD|AVENUE|FLOOR|RESIDENCE|HOUSE|BEHIND|APARTMENT|[A-Z]+\s+ESTATE)\b/i;
const addressOnly = /^(?:N\s*[/.-]\s*A\.?|GHANA|ACCRA|KUMASI|TEMA|GREATER ACCRA)$/i;
const divider = /^(?:account summary|summary of transactions|statement of account|transaction(?:s| history| details)?|value date|posting date|description|debits?|credits?|balance|page\s+\d+|sample)\s*$/i;
const contactContext = /^(?:e\s*[:：]|m\s*[:：]|(?:customer\s+(?:no|number)|branch|product)\b)/i;
const phoneSuffix = /(?:[,;]\s*|\s{2,})((?:\+233|0)\s*(?:\d[ -]?){8,10})$/;
const reportDate = /^(?:date)$/i;
const continuedField = (field: StatementField) => field === "holder" ? 2 : field === "street" || field === "branchAddress" ? 5 : 1;
const samePage = (left: TextBlock, right: TextBlock) => left.part === right.part
  && (left.part !== "pdf" || (left.page ?? left.location) === (right.page ?? right.location))
  && (left.page === undefined || right.page === undefined || left.page === right.page);

function labelMatches(text: string) {
  return Array.from(text.matchAll(labelsInText)).filter((match) => {
    const key = labelKey(match[2]);
    if (key.length === 1 && !/[:=：]/.test(match[3])) return false;
    return match.index === 0 || /[:=：]/.test(match[3]) || /[;|]\s*$|\s{2}$/.test(text.slice(0, match.index + match[1].length));
  });
}

function segment(block: TextBlock, from = 0, to = block.text.length): FieldSegment {
  const raw = block.text.slice(from, to);
  const original = raw.trim();
  return { block, original, start: block.start + from + raw.indexOf(original) };
}

function transactionSummaryMatches(blocks: TextBlock[]) {
  const rows = Map.groupBy(blocks.filter((block) => block.row && !block.transaction), (block) => `${block.part}:${block.row}`);
  const candidates = Array.from(rows.values()).flatMap(([label, amount, ...remaining]) => {
    if (remaining.length || (label.part !== "pdf" && label.table === undefined)) return [];
    // PDF extraction may combine two nearby cells into a single text block.
    const inline = !amount && label.part === "pdf"
      ? /^(\s*(?:total\s+)?(?:debits?|credits?|deposits?|withdrawals?|dr|cr)(?:\s*[:：]\s*|\s+))(\S.*)$/i.exec(label.text) : null;
    const direction = transactionSummaryDirection(inline ? inline[1] : label.text);
    if (!direction || (!amount && !inline)) return [];
    const value = amount ? segment(amount) : segment(label, inline?.[1].length);
    return parseMoney(value.original) === null ? [] : [{ direction, label, value } as const];
  });
  const groups = Map.groupBy(candidates, ({ label }) => `${label.part}:${label.part === "pdf" ? label.page : label.table}`);
  return Array.from(groups.values()).flatMap((group) => group.filter(({ direction, label, value }) => group.some((other) => {
    if (other.direction === direction || !samePage(label, other.label)) return false;
    if (label.part !== "pdf") return true;
    if (label.x === undefined || label.y === undefined || other.label.x === undefined || other.label.y === undefined) return false;
    const height = Math.max(label.height ?? 12, other.label.height ?? 12);
    if (Math.abs(label.x - other.label.x) > height * 2 || Math.abs(label.y - other.label.y) > height * 5) return false;
    const left = value.block;
    const right = other.value.block;
    return left === label || right === other.label || (left.x !== undefined && right.x !== undefined && Math.abs(left.x - right.x) <= height * 2)
      || (left.right !== undefined && right.right !== undefined && Math.abs(left.right - right.right) <= height * 2);
  })));
}

function makeMatch(field: StatementField, segments: FieldSegment[], inferred = false): StatementFieldMatch {
  const { block, start } = segments[0];
  const confidence = segments.flatMap(({ block }) => block.ocrConfidence === undefined ? [] : [block.ocrConfidence]);
  return {
    id: `${block.part}:${start}`, field, start, original: segments.map((piece) => piece.suffix ? piece.original.slice(0, -piece.suffix.length) : piece.original).join("\n"),
    part: block.part, location: block.location, page: block.page, inferred, segments, ocrConfidence: confidence.length ? Math.min(...confidence) : undefined,
  };
}

export const fieldSegments = (field: StatementFieldMatch) => field.segments ?? [{ start: field.start, original: field.original,
  block: { part: field.part, start: field.start, text: field.original, location: field.location, page: field.page } }];

export function holderMatchesForProfile(fields: StatementFieldMatch[]) {
  return fields.filter((match) => match.field === "holder" && (!match.inferred || match.addressHeading)
    && (match.ocrConfidence ?? 100) >= 75);
}

export function planStatementTextLines(segments: FieldSegment[], value: string) {
  const lines = value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  return segments.map((piece, index) => {
    const line = index === segments.length - 1 ? lines.slice(index).join("\n") : lines[index] ?? "";
    const updated = line ? line + (piece.suffix ?? "") : "";
    return { original: piece.original, sourceIndex: piece.start, updated, selected: true,
      metadata: true, collapse: index > 0 && !updated && piece.original === piece.block.text.trim() };
  });
}

export function approvedFieldReplacements({ fields, edits }: StatementFieldReviewState, profile: StatementProfile, reporting: ReportingTime) {
  const used = new Map<string, FieldSegment[]>();
  return fields.flatMap((field) => {
    const edit = edits[field.id];
    if (!edit?.approved) return [];
    const value = (edit.value ?? fieldReplacement(field, profile, reporting)).trim();
    if (!value) throw new Error(`Enter a replacement for “${field.original}” or skip that occurrence.`);
    if (field.field === "currency" && !/^[A-Z]{3}$/i.test(value)) throw new Error("Use a three-letter currency code.");
    if (value === field.original) return [];
    const segments = fieldSegments(field);
    const prior = used.get(field.part) ?? [];
    if (segments.some((piece) => prior.some((item) => piece.start < item.start + item.original.length
      && item.start < piece.start + piece.original.length))) throw new Error("Two approved fields overlap. Skip one of those matches before exporting.");
    used.set(field.part, [...prior, ...segments]);
    return [{ field, value, segments }];
  });
}

function plausibleName(text: string, allowSingle = false) {
  return /^[\p{L}][\p{L}\p{M}\s’'&.,-]{1,110}$/u.test(text) && (allowSingle || /\s/.test(text))
    && !addressStart.test(text) && !addressOnly.test(text) && !product.test(text)
    && !/\b(?:BANK|STATEMENT|SUMMARY|ACCOUNT|BALANCE|SAVINGS|BRANCH|TOTAL|CREDIT|DEBIT|SAMPLE|PAGE)\b/i.test(text);
}

/** Use a cell/column, not raw reading order, for the next visual line. */
function neighbor(blocks: TextBlock[], index: number, mode: "adjacent" | "below", indent = false) {
  const current = blocks[index];
  for (let i = index + 1; i < Math.min(index + 18, blocks.length); i++) {
    const next = blocks[i];
    if (!samePage(current, next)) break;
    if (next.transaction || divider.test(next.text.trim())) break;
    if (current.x !== undefined && current.y !== undefined && next.x !== undefined && next.y !== undefined) {
      const drop = current.y - next.y;
      if (drop > Math.max(32, (current.height ?? 12) * 2.7)) break;
      if (mode === "adjacent" && current.row === next.row) return i;
      if (mode === "below" && current.row !== next.row && drop > 3
        && Math.abs(current.x - next.x) <= (indent ? 38 : 16)) return i;
      if (mode === "adjacent" && current.row !== next.row) break;
      continue;
    }
    if (current.table !== next.table) return !current.row && i === index + 1 ? i : undefined;
    if (!current.row || !next.row) return i === index + 1 ? i : undefined;
    if (mode === "adjacent") return next.row === current.row && (current.column === undefined || next.column === undefined
      || next.column === current.column + 1) ? i : undefined;
    if (next.column === current.column || next.column === undefined && i === index + 1) return i;
  }
  return undefined;
}

export function detectStatementFields(blocks: TextBlock[]) {
  const found = new Map<string, StatementFieldMatch>();
  const used = new Set<string>();
  const key = (part: string, start: number) => `${part}:${start}`;
  const add = (field: StatementField, pieces: FieldSegment[], inferred = false, addressHeading?: boolean) => {
    if (!pieces.length || pieces.some(({ start, block }) => used.has(key(block.part, start)))) return;
    const match = makeMatch(field, pieces, inferred);
    found.set(match.id, addressHeading ? { ...match, addressHeading } : match);
    pieces.forEach(({ start, block }) => used.add(key(block.part, start)));
  };
  const consume = (field: StatementField, index: number, from: number, to: number, allowContinuation: boolean, label: string) => {
    const first = segment(blocks[index], from, to);
    if (!validValue(field, first.original) || divider.test(first.original)) return false;
    if (field === "reporting" && reportDate.test(label) && !parseReportTime(first.original)) return false;
    if (field === "holder" && (!plausibleName(first.original, true) && !/\d/.test(first.original) && (addressStart.test(first.original) || addressOnly.test(first.original)))) return false;
    const pieces = [first];
    while (allowContinuation && pieces.length < continuedField(field)) {
      const below = neighbor(blocks, index, "below");
      if (below === undefined) break;
      const next = segment(blocks[below]);
      if (!next.original || labelMatches(next.original)[0]?.index === 0 || contactContext.test(next.original)
        || /^N\s*\/\s*A\.?$/i.test(next.original) || parseStatementEntry(next.original)) break;
      if (field === "holder" && !plausibleName(next.original, true)) break;
      if (field === "holder" && !/\s/.test(next.original) && /^(?:shop|building|office|estate|road)$/i.test(next.original)) break;
      pieces.push(next);
      index = below;
      if (/^ghana$/i.test(next.original)) break;
    }
    add(field, pieces);
    return true;
  };
  const labelRemainders = new Set<number>();
  for (const [index, block] of blocks.entries()) {
    if (block.transaction || labelRemainders.has(index)) continue;
    const adjacent = neighbor(blocks, index, "adjacent");
    const below = neighbor(blocks, index, "below", true);
    // A split label can end in a separate line/cell, with the value
    // either following the suffix or aligned under the label.
    if (!/[:=：]/.test(block.text) && /^(?:account|acct|a\/c|customer|branch|statement|period|name of)\s*$/i.test(block.text.trim())) {
      let joined = false;
      for (const continuation of new Set([adjacent, below])) {
        if (continuation === undefined) continue;
        const suffix = /^(?:name|no\.?|number|address|class|type|period|from|to|account)\b\.?\s*[:=：]?\s*/i.exec(blocks[continuation].text);
        const field = suffix && aliasMap.get(labelKey(`${block.text} ${suffix[0]}`));
        if (!suffix || !field) continue;
        if (!consume(field, continuation, suffix[0].length, blocks[continuation].text.length, true, "")) {
          for (const value of new Set([neighbor(blocks, continuation, "adjacent"), neighbor(blocks, continuation, "below", true)])) {
            if (value !== undefined && consume(field, value, 0, blocks[value].text.length, true, "")) break;
          }
        }
        labelRemainders.add(continuation);
        joined = true;
        break;
      }
      if (joined) continue;
    }
    const here = labelMatches(block.text);
    for (const [labelIndex, match] of here.entries()) {
      const field = aliasMap.get(labelKey(match[2]))!;
      const nextLabel = here[labelIndex + 1];
      const start = match.index + match[0].length;
      const stop = nextLabel?.index ?? block.text.length;
      const end = stop - (nextLabel ? block.text.slice(start, stop).match(/\s*[;|]\s*$/)?.[0].length ?? 0 : 0);
      if (consume(field, index, start, end, !nextLabel, match[2]) || block.text.slice(start, end).trim() || nextLabel) continue;
      for (const value of new Set([adjacent, below])) {
        if (value === undefined) continue;
        const line = blocks[value].text;
        const inline = labelMatches(line)[0];
        if (inline?.index === 0) continue;
        if (consume(field, value, 0, inline?.index ?? line.length, !inline, match[2])) break;
      }
    }
  }

  for (const { direction, value } of transactionSummaryMatches(blocks)) add(direction, [value]);

  // GCB-style unlabelled address blocks: require an address anchor and
  // nearby contact/customer metadata before suggesting a name/address.
  for (const [index, block] of blocks.entries()) {
    if (block.transaction) continue;
    const value = segment(block);
    const nearby = blocks.slice(Math.max(0, index - 3), index + 10).filter((other) => samePage(block, other));
    const below = neighbor(blocks, index, "below", true);
    const following = blocks[index + 1];
    const next = below !== undefined && addressStart.test(blocks[below].text) ? below
      : following && block.x === undefined && samePage(block, following) && addressStart.test(following.text)
        && !following.transaction && !labelMatches(following.text)[0] ? index + 1 : undefined;
    const displayName = block.bold || value.original === value.original.toUpperCase();
    const prominent = plausibleName(value.original) && displayName;
    if (displayName && !aliasMap.has(labelKey(value.original)) && plausibleName(value.original, true) && next !== undefined && addressStart.test(blocks[next].text)
      && nearby.some((other) => contactContext.test(other.text.trim()))) {
      add("holder", [value], true, true);
      const address: FieldSegment[] = [];
      let line: number | undefined = next;
      while (line !== undefined && address.length < 5) {
        const text = blocks[line].text.trim();
        if (labelMatches(text)[0]?.index === 0 || contactContext.test(text) || parseStatementEntry(text) || /^N\s*\/\s*A$/i.test(text)) break;
        const suffix = blocks[line].text.trimEnd().match(phoneSuffix);
        const separator = suffix?.[0].match(/^[,;]/)?.[0];
        const cut = suffix?.index === undefined ? undefined : suffix.index + (separator?.length ?? 0);
        address.push({ ...segment(blocks[line], 0, cut), suffix: separator });
        if (suffix?.index !== undefined) {
          const phone = segment(blocks[line], suffix.index + suffix[0].lastIndexOf(suffix[1]));
          if (validValue("phone", phone.original)) add("phone", [phone], true);
        }
        if (suffix || /^ghana$/i.test(text)) break;
        line = neighbor(blocks, line, "below");
      }
      add("street", address.filter((piece) => piece.original), true);
    } else if (prominent && nearby.some((other) => /^account summary$/i.test(other.text.trim()))) {
      add("holder", [value], true);
    }
    if (product.test(value.original) && nearby.some((other) => /account|customer|branch/i.test(other.text))) add("accountType", [value], true);
  }

  // Repeated standalone IDs in recurring Word parts and PDF page margins.
  const accounts = new Set(Array.from(found.values()).filter(({ field }) => field === "accountNumber").map(({ original }) => original));
  const names = new Set(holderMatchesForProfile(Array.from(found.values())).map(({ original }) => labelKey(original)));
  for (const [index, block] of blocks.entries()) {
    const margin = block.part === "pdf" ? block.y !== undefined && block.pageHeight !== undefined && (block.y < 85 || block.y > block.pageHeight - 125) : block.part !== "word/document.xml";
    const trimmed = block.text.trim();
    if (!block.transaction && margin && accounts.has(trimmed)) add("accountNumber", [segment(block)], true);
    // Some templates repeat the same bold name as separate runs/paragraphs.
    const repeated = [blocks[index - 1], blocks[index + 1]].some((other) => other && samePage(block, other)
      && labelKey(other.text) === labelKey(trimmed));
    if (!block.transaction && (margin || repeated) && (block.bold || trimmed === trimmed.toUpperCase())
      && plausibleName(trimmed) && names.has(labelKey(trimmed))) add("holder", [segment(block)], true, true);
  }
  return Array.from(found.values());
}

export function findManualFields(blocks: TextBlock[], query: string, detected: StatementFieldMatch[]) {
  const needle = query.trim();
  if (needle.length < 2 || needle.length > 300 || /\bsample\b/i.test(needle)) return [];
  const reserved = Map.groupBy(detected.flatMap(fieldSegments), ({ block }) => block.part);
  const matches: StatementFieldMatch[] = [];
  const pattern = new RegExp(`(?<![\\p{L}\\p{N}])${needle.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s+")}(?![\\p{L}\\p{N}])`, "giu");
  const find = (parts: { block: TextBlock; offset: number }[], text: string) => {
    for (const match of text.matchAll(pattern)) {
      const firstEnd = parts[0].block.text.length;
      if (match.index >= firstEnd || (parts.length > 1 && match.index + match[0].length <= firstEnd)) continue;
      const pieces = parts.flatMap(({ block, offset }) => {
        const from = Math.max(0, match.index - offset);
        const to = Math.min(match.index + match[0].length - offset, block.text.length);
        return to > from ? [segment(block, from, to)] : [];
      });
      if (!pieces.length || pieces.some((piece) => reserved.get(piece.block.part)?.some(({ start, original }) =>
        piece.start < start + original.length && start < piece.start + piece.original.length))) continue;
      const candidate = makeMatch("manual", pieces);
      if (!matches.some(({ id }) => id === candidate.id)) matches.push(candidate);
    }
  };
  for (const [index, block] of blocks.entries()) {
    if (block.transaction) continue;
    const parts = [{ block, offset: 0 }];
    find(parts, block.text);
    if (!/\s/.test(needle)) continue;
    let text = block.text;
    let cursor = index;
    while (parts.length < 4) {
      const next = neighbor(blocks, cursor, "below");
      if (next === undefined || blocks[next].transaction) break;
      const aligned = blocks[next];
      parts.push({ block: aligned, offset: text.length + 1 });
      text += `\n${aligned.text}`;
      cursor = next;
    }
    if (parts.length > 1) find(parts, text);
  }
  return matches;
}

const templatePlaceholders: Record<string, StatementField> = {
  account_holder: "holder", account_number: "accountNumber", customer_number: "customerNumber", account_type: "accountType",
  address: "street", street: "street", area: "area", digital_address: "digitalAddress", city: "city", region: "region",
  branch: "branch", branch_address: "branchAddress", phone: "phone", email: "email", bank_name: "bank",
  statement_period: "period", period_start: "periodStart", period_end: "periodEnd", reporting_time: "reporting",
  reporting_date: "reportingDate", reporting_clock: "reportingClock", timezone: "timezone", currency: "currency", currency_symbol: "symbol",
};

export function detectTemplateStatementFields(blocks: TextBlock[]) {
  const fields = detectStatementFields(blocks);
  const existing = Map.groupBy(fields.flatMap(fieldSegments), ({ block }) => block.part);
  for (const block of blocks) {
    if (block.transaction) continue;
    for (const token of block.text.matchAll(/\{\{\s*([a-z_]+)\s*\}\}/gi)) {
      const key = token[1].toLowerCase();
      if (!Object.hasOwn(templatePlaceholders, key)) continue;
      const piece = segment(block, token.index, token.index + token[0].length);
      const overlap = existing.get(block.part)?.some(({ start, original }) => piece.start < start + original.length
        && start < piece.start + piece.original.length);
      if (!overlap) fields.push(makeMatch(templatePlaceholders[key], [piece]));
    }
  }
  return fields.sort((a, b) => a.part.localeCompare(b.part) || a.start - b.start);
}

export function profileFromFields(fields: StatementFieldMatch[], defaults: StatementProfile) {
  const profile = { ...defaults };
  const seen = new Set<StatementField>();
  let reporting: ReportingTime | null = null;
  for (const field of fields) {
    if (field.inferred || /\{\{[\s\S]*\}\}/.test(field.original)) continue;
    if (!seen.has(field.field) && Object.hasOwn(profile, field.field) && (!profile[field.field as keyof StatementProfile] || field.field === "currency")) {
      const key = field.field as keyof StatementProfile;
      profile[key] = key === "periodStart" || key === "periodEnd" ? parseStatementEntry(field.original)?.date ?? "" : field.original;
      seen.add(field.field);
    }
    if (field.field === "reporting" && !reporting) reporting = parseReportTime(field.original);
    if (field.field === "period" && !profile.periodStart && !profile.periodEnd) {
      const [first, last] = field.original.split(/\s+(?:to|[-–—])\s+/i);
      profile.periodStart = parseStatementEntry(first)?.date ?? "";
      profile.periodEnd = parseStatementEntry(last ?? "")?.date ?? "";
    }
  }
  return { profile, reporting };
}

export function profileFieldValue(field: StatementField, profile: StatementProfile, reporting: ReportingTime) {
  if (field === "reporting") return `${reporting.date} ${reporting.time} ${reporting.timezone}`;
  if (field === "reportingDate") return reporting.date;
  if (field === "reportingClock") return reporting.time;
  if (field === "timezone") return reporting.timezone;
  if (field === "period") return profile.periodStart && profile.periodEnd ? `${profile.periodStart} to ${profile.periodEnd}` : "";
  return Object.hasOwn(profile, field) ? profile[field as keyof StatementProfile] : "";
}

export function fieldReplacement(match: StatementFieldMatch, profile: StatementProfile, reporting: ReportingTime) {
  if (match.field === "reporting") {
    if (statementTime(match.original)) return reporting.time;
    const style = /^(\p{L}{3}) (\p{L}{3}) (\d{1,2}) (\d{2}:\d{2}:\d{2}) (\S+) (\d{4})$/u.exec(match.original);
    if (style) {
      const date = new Date(`${reporting.date}T00:00:00Z`);
      const weekday = new Intl.DateTimeFormat("en-GB", { weekday: "short", timeZone: "UTC" }).format(date);
      const month = new Intl.DateTimeFormat("en-GB", { month: "short", timeZone: "UTC" }).format(date);
      return `${weekday} ${month} ${String(date.getUTCDate()).padStart(style[3].length, "0")} ${reporting.time.length === 5 ? reporting.time + ":00" : reporting.time} ${reporting.timezone} ${date.getUTCFullYear()}`;
    }
  }
  const computed = profileFieldValue(match.field, profile, reporting);
  if (computed && /^(?:periodStart|periodEnd|reportingDate)$/.test(match.field)) {
    return parseStatementEntry(match.original)?.style.format(new Date(`${computed}T00:00:00Z`)) ?? computed;
  }
  return computed || match.original;
}

export function uploadedProfile(
  profile: StatementProfile, reporting: ReportingTime, shift: Pick<StatementSettings, "shiftMonths" | "preserveMonthEnd">,
  snapshot: StatementSnapshot | null = null,
) {
  if (snapshot) return { profile: snapshot.profile, reporting: snapshot.reporting };
  const months = statementMonthShift(shift);
  const shifted = { ...profile };
  for (const key of ["periodStart", "periodEnd"] as const) {
    if (shifted[key]) shifted[key] = shiftStatementDate(shifted[key], months, shift.preserveMonthEnd, "Statement period");
  }
  if (shifted.periodStart && shifted.periodEnd && shifted.periodStart > shifted.periodEnd) throw new Error("The statement start must be before the statement end.");
  return { profile: shifted, reporting: resolveReportingTime(reporting, shift) };
}
