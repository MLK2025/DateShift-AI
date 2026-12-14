import { parseMoney } from "./ledger";
import { templateDate } from "./mock-ledger";
import { resolveReportingTime, shiftStatementDate, statementMonthShift, statementTime, type ReportingTime, type StatementProfile, type StatementSettings, type StatementSnapshot } from "./sample-statement";

export const statementFieldLabels = {
  holder: "Account holder", branch: "Branch", accountNumber: "Account number", accountType: "Account type",
  reporting: "Reporting time", reportingDate: "Reporting date", reportingClock: "Reporting clock", timezone: "Reporting timezone",
  bank: "Bank name", street: "Address", area: "Area or suburb", digitalAddress: "Digital address",
  city: "City", region: "Region", currency: "Currency", symbol: "Currency symbol", period: "Statement period",
  periodStart: "Statement start", periodEnd: "Statement end", opening: "Opening balance", closing: "Closing balance",
  debit: "Total debits", credit: "Total credits", salary: "Salary paid",
} as const;

export type StatementField = keyof typeof statementFieldLabels;
export type TextBlock = { part: string; location: string; start: number; text: string; row?: string; column?: number };
export type StatementFieldMatch = {
  id: string; field: StatementField; original: string; start: number; part: string; location: string; inferred?: boolean;
};
export type FieldEdit = { approved: boolean; value?: string };

const labels: Record<StatementField, string[]> = {
  holder: ["account holder name", "account holder", "customer name", "name of the account", "name of account", "account name", "business name"],
  branch: ["bank branch", "branch name", "branch"],
  accountNumber: ["account number", "account no", "acct number", "acct no", "a/c number", "a/c no", "account #"],
  accountType: ["account type or product", "account type", "account class", "product name", "product", "account product"],
  reporting: ["reporting time", "report time", "generated on", "generated at", "date generated", "printed on", "statement generated", "report timestamp", "date"],
  reportingDate: ["reporting date", "statement generation date", "report date"],
  reportingClock: ["reporting clock", "time generated", "report clock"],
  timezone: ["reporting timezone", "time zone", "timezone"],
  bank: ["bank name", "bank"],
  street: ["postal address", "street address", "address", "street"],
  area: ["area or suburb", "suburb", "area"],
  digitalAddress: ["digital address", "ghana post gps"],
  city: ["city"], region: ["region"], currency: ["currency code", "currency"], symbol: ["currency symbol"],
  period: ["statement period", "period"], periodStart: ["statement start date", "statement start", "period start"],
  periodEnd: ["statement end date", "statement end", "period end"],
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
  const clean = text.trim();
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
  if (!value || value.length > 180 || /^sample$/i.test(value) || aliasMap.has(labelKey(value))) return false;
  if (field === "accountNumber") return /\d/.test(value) && /^[\p{L}\p{N} /._-]{4,45}$/u.test(value) && !dateInText.test(value);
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

export function detectStatementFields(blocks: TextBlock[]) {
  const found = new Map<string, StatementFieldMatch>();
  const add = (block: TextBlock, field: StatementField, from: number, to: number, inferred = false) => {
    const raw = block.text.slice(from, to);
    const original = raw.trim();
    if (!validValue(field, original)) return false;
    const start = block.start + from + raw.indexOf(original);
    const id = `${block.part}:${start}`;
    if (!found.has(id)) found.set(id, { id, field, original, start, part: block.part, location: block.location, inferred });
    return true;
  };
  const follow = (index: number, distance: number) => {
    const current = blocks[index];
    const next = blocks[index + distance];
    if (!next || next.part !== current.part || (current.part === "pdf" && current.location !== next.location)) return null;
    if (current.row && current.column !== undefined && next.row !== current.row && next.column !== current.column) return null;
    return next;
  };
  for (const [index, block] of blocks.entries()) {
    const here = Array.from(block.text.matchAll(labelsInText));
    for (const [labelIndex, match] of here.entries()) {
      const field = aliasMap.get(labelKey(match[2]))!;
      const nextLabel = here[labelIndex + 1];
      const start = match.index + match[0].length;
      const stop = nextLabel?.index ?? block.text.length;
      const separator = nextLabel ? block.text.slice(start, stop).match(/\s*[;|]\s*$/)?.[0].length ?? 0 : 0;
      const end = stop - separator;
      // Without punctuation or a wide gap, only the first label begins a field.
      if (match.index > 0 && !/[:=：]/.test(match[3]) && !/\s{2}$/.test(block.text.slice(0, match.index + match[1].length))) continue;
      if (field === "reporting" && labelKey(match[2]) === "date" && !parseReportTime(block.text.slice(start, end))) continue;
      if (add(block, field, start, end) || block.text.slice(start, end).trim() || nextLabel) continue;
      const neighbor = follow(index, 1);
      if (neighbor) add(neighbor, field, 0, neighbor.text.length);
    }
    // Some templates put the two halves of an account label in separate cells.
    const next = follow(index, 1);
    const value = follow(index, 2);
    if (next && value) {
      const combined = aliasMap.get(labelKey(`${block.text} ${next.text}`));
      if (combined && !aliasMap.has(labelKey(block.text))) add(value, combined, 0, value.text.length);
    }
  }
  for (const [index, block] of blocks.entries()) {
    const nearby = blocks.slice(Math.max(0, index - 3), index + 4).filter((other) => other.part === block.part);
    if (product.test(block.text.trim()) && nearby.some((other) => /account|customer|branch/i.test(other.text))) add(block, "accountType", 0, block.text.length, true);
    if (/^\s*[\p{Lu}][\p{Lu}\s’'&.-]{3,65}\s*$/u.test(block.text) && /\s/.test(block.text.trim())
      && !/\b(?:BANK|STATEMENT|SUMMARY|ACCOUNT|BALANCE|SAVINGS|BRANCH|TOTAL|CREDIT|DEBIT|SAMPLE)\b/i.test(block.text)
      && nearby.some((other) => /account summary|account number|account no\.?/i.test(other.text))) {
      add(block, "holder", 0, block.text.length, true);
    }
  }
  return Array.from(found.values());
}

export function profileFromFields(fields: StatementFieldMatch[], defaults: StatementProfile) {
  const profile = { ...defaults };
  const seen = new Set<StatementField>();
  let reporting: ReportingTime | null = null;
  for (const field of fields) {
    if (field.inferred) continue;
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
  return match.field === "reporting" && statementTime(match.original)
    ? reporting.time : profileFieldValue(match.field, profile, reporting) || match.original;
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
