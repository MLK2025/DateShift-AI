import { rebalanceUnits, type FigureStrategy } from "./figure-engine";
import { ghDescription, type GhTemplate } from "./ghana-descriptions";
import { formatMoney, parseMoney } from "./ledger";
import { shiftParts } from "./month-shift";
import { mockTransactionSerial, type MockFlow, type MockTransaction } from "./mock-transactions";

const zero = BigInt(0);
const maxMoney = BigInt("99999999999999999999");
const sum = (values: bigint[]) => values.reduce((total, amount) => total + amount, zero);

export const profileFields = {
  holder: "Account holder", street: "Street", area: "Area or suburb", digitalAddress: "Digital address",
  city: "City", region: "Region", bank: "Bank name", branch: "Branch", accountNumber: "Account number",
  customerNumber: "Customer number", branchAddress: "Branch address", phone: "Phone", email: "Email",
  accountType: "Account type or product", currency: "Currency code", symbol: "Currency symbol",
  periodStart: "Statement start", periodEnd: "Statement end",
} as const;

export type StatementProfile = Record<keyof typeof profileFields, string>;
export const initialProfile: StatementProfile = {
  holder: "", street: "", area: "", digitalAddress: "", city: "", region: "", bank: "", branch: "",
  accountNumber: "", customerNumber: "", branchAddress: "", phone: "", email: "", accountType: "", currency: "GHS", symbol: "", periodStart: "", periodEnd: "",
};

export type ReportingTime = { date: string; time: string; timezone: string };
export type StatementRow = {
  id: string;
  date: string;
  time: string;
  description: string;
  reference: string;
  category: string;
  flow: MockFlow | "opening";
  payroll: boolean;
  amount: bigint;
  locked: boolean;
};
export type RowEdit = Partial<Pick<StatementRow, "date" | "time" | "description" | "locked" | "payroll">> & { amount?: string; flow?: MockFlow };

export type StatementSettings = {
  opening: string;
  debit: string;
  credit: string;
  closing: string;
  strategy: FigureStrategy;
  salaryMode: "rows" | "total" | "payees";
  salaryTotal: string;
  payeeAmount: string;
  payeeCount: string;
  allowances: string;
  reimbursements: string;
  deductions: string;
  shiftMonths: string;
  preserveMonthEnd: boolean;
};

export const initialStatementSettings: StatementSettings = {
  opening: "", debit: "", credit: "", closing: "", strategy: "proportional", salaryMode: "rows",
  salaryTotal: "", payeeAmount: "", payeeCount: "", allowances: "", reimbursements: "", deductions: "",
  shiftMonths: "0", preserveMonthEnd: true,
};

export function sampleTransactionRow(row: MockTransaction): StatementRow {
  return {
    id: row.reference, date: row.date, time: "", description: row.description, reference: row.reference,
    category: row.category, flow: row.flow, payroll: row.category === "Payroll", amount: BigInt(row.minorUnits), locked: false,
  };
}

export type StatementSnapshot = {
  syntheticTest?: boolean;
  profile: StatementProfile;
  reporting: ReportingTime;
  rows: (StatementRow & { debit: bigint; credit: bigint; balance: bigint })[];
  opening: bigint;
  closing: bigint;
  debitTotal: bigint;
  creditTotal: bigint;
  salary: { paid: bigint; base: bigint; allowances: bigint; reimbursements: bigint; deductions: bigint; rows: number };
};

type StatementInput = {
  rows: StatementRow[];
  edits: Record<string, RowEdit>;
  profile: StatementProfile;
  reporting: ReportingTime;
  settings: StatementSettings;
  opening: bigint;
  descriptions?: { templates: GhTemplate[]; excluded: string[]; company: string; batch: number };
};

function amount(value: string, label: string, currency: string, signed = false) {
  const parsed = parseMoney(value, currency);
  if (parsed === null || (!signed && parsed < zero)) {
    throw new Error(`${label} needs ${signed ? "a valid amount" : "a nonnegative amount"} with up to two decimal places.`);
  }
  return parsed;
}

function optionalAmount(value: string, label: string, currency: string, signed = false) {
  return value.trim() ? amount(value, label, currency, signed) : null;
}

export function shiftStatementDate(value: string, shift: number, monthEnd: boolean, label: string) {
  const date = new Date(`${value}T00:00:00Z`);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value) || !Number.isFinite(date.getTime())
    || date.toISOString().slice(0, 10) !== value || date.getUTCFullYear() < 1900) throw new Error(`${label} needs a valid date.`);
  const shifted = shiftParts(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate(), shift, monthEnd);
  if (shifted.year < 1900 || shifted.year > 9999) throw new Error(`${label} is outside the supported date range after shifting.`);
  return new Date(Date.UTC(shifted.year, shifted.month, shifted.day)).toISOString().slice(0, 10);
}

export function statementTime(value: string) {
  return /^(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(value) ? value : null;
}

export function statementMonthShift(settings: Pick<StatementSettings, "shiftMonths">) {
  const months = Number(settings.shiftMonths);
  if (!Number.isInteger(months) || Math.abs(months) > 120) throw new Error("Enter a date shift from -120 through 120 whole months.");
  return months;
}

export function resolveReportingTime(input: ReportingTime, settings: Pick<StatementSettings, "shiftMonths" | "preserveMonthEnd">) {
  const reporting = { ...input, date: shiftStatementDate(input.date, statementMonthShift(settings), settings.preserveMonthEnd, "Reporting date"),
    timezone: input.timezone.trim() };
  if (!statementTime(reporting.time)) throw new Error("Enter a reporting time in HH:MM or HH:MM:SS.");
  try {
    if (!reporting.timezone || !/^[A-Za-z0-9_+\-/:]+$/.test(reporting.timezone)) throw new Error();
    new Intl.DateTimeFormat("en-GH", { timeZone: reporting.timezone });
  } catch {
    throw new Error("Enter a supported reporting timezone such as GMT or Africa/Accra.");
  }
  return reporting;
}

// Equal adjustments stop each row at zero and redistribute any excess.
// Proportional and final-row adjustments use the shared figure allocator.
function allocate(values: bigint[], target: bigint, strategy: FigureStrategy) {
  if (!values.length) return values;
  if (strategy !== "equal") return rebalanceUnits(values, target, strategy);
  const result = [...values];
  let active = values.map((_, index) => index);
  while (active.length) {
    const share = rebalanceUnits(active.map((index) => values[index]), target, "equal");
    const remaining = active.filter((index, i) => {
      result[index] = share[i] < zero ? zero : share[i];
      return share[i] >= zero;
    });
    if (remaining.length === active.length) break;
    active = remaining;
  }
  return result;
}

function setGroupTotal(rows: StatementRow[], target: bigint, adjustable: (row: StatementRow) => boolean, strategy: FigureStrategy, label: string) {
  const changeable = rows.filter(adjustable);
  const fixed = sum(rows.filter((row) => !adjustable(row)).map((row) => row.amount));
  if (fixed > target) throw new Error(`${label} is below the ${formatMoney(fixed)} already committed to locked or payroll rows.`);
  const remaining = target - fixed;
  if (!changeable.length && remaining !== zero) throw new Error(`${label} cannot be reached. Unlock or add an eligible row.`);
  const values = allocate(changeable.map((row) => row.amount), remaining, strategy);
  if (values.some((value) => value < zero)) throw new Error(`${label} requires a negative amount on the final unlocked row. Use another adjustment method or unlock a larger row.`);
  changeable.forEach((row, index) => { row.amount = values[index]; });
}

const total = (rows: StatementRow[]) => sum(rows.map((row) => row.amount));
const flexible = (row: StatementRow) => !row.locked && !row.payroll;

function adjustForClosing(debits: StatementRow[], credits: StatementRow[], difference: bigint, debitTarget: bigint | null, creditTarget: bigint | null, strategy: FigureStrategy) {
  if (difference === zero) return;
  if (debitTarget !== null && creditTarget !== null) {
    throw new Error("The specified opening balance, debit total, and credit total conflict with the closing target.");
  }

  const raiseClosing = difference > zero;
  const increase = raiseClosing ? credits : debits;
  const decrease = raiseClosing ? debits : credits;
  const increaseTotal = total(increase);
  const decreaseTotal = total(decrease);
  const increaseRows = (raiseClosing ? creditTarget : debitTarget) === null ? increase.filter(flexible) : [];
  const decreaseRows = (raiseClosing ? debitTarget : creditTarget) === null ? decrease.filter(flexible) : [];
  const increaseRoom = increaseRows.length && increaseTotal < maxMoney ? maxMoney - increaseTotal : zero;
  const decreaseRoom = strategy === "last" ? decreaseRows.at(-1)?.amount ?? zero : total(decreaseRows);
  const magnitude = raiseClosing ? difference : -difference;
  if (increaseRoom + decreaseRoom < magnitude) {
    throw new Error("The closing target cannot be reached with these debit and credit constraints. Unlock eligible rows, change the adjustment method, or clear a side total.");
  }

  // Split the net change between the two sides. Clamp to what each side
  // can contribute without changing locked rows or taking an amount below zero.
  // Any odd minor unit goes to the side that increases.
  const preferredIncrease = magnitude - magnitude / BigInt(2);
  const minIncrease = magnitude > decreaseRoom ? magnitude - decreaseRoom : zero;
  const increaseBy = preferredIncrease < minIncrease ? minIncrease : preferredIncrease > increaseRoom ? increaseRoom : preferredIncrease;
  const decreaseBy = magnitude - increaseBy;
  if (increaseBy) setGroupTotal(increase, increaseTotal + increaseBy, flexible, strategy, raiseClosing ? "Credit total" : "Debit total");
  if (decreaseBy) setGroupTotal(decrease, decreaseTotal - decreaseBy, flexible, strategy, raiseClosing ? "Debit total" : "Credit total");
}

function allocateDescriptionReferences(rows: StatementRow[], edits: StatementInput["edits"], batch: number) {
  const reserved = new Set(rows.flatMap(({ id, reference, description }) => [
    reference.trim().toUpperCase(), ...((edits[id]?.description ?? description).toUpperCase().match(/\bTXN\d+\b/g) ?? []),
  ]));
  let sequence = 0;
  const assigned = new Map<string, string>();
  for (const row of rows) {
    if (row.flow === "opening" || edits[row.id]?.description !== undefined) continue;
    let reference: string;
    do { reference = `TXN${mockTransactionSerial(batch, sequence++)}`; } while (reserved.has(reference));
    assigned.set(row.id, reference);
  }
  return assigned;
}

export function prepareSampleStatement(input: StatementInput): StatementSnapshot {
  const { settings, edits } = input;
  const currency = input.profile.currency.trim().toUpperCase() || "GHS";
  if (!/^[A-Z]{3}$/.test(currency)) throw new Error("Enter a three-letter currency code such as GHS.");
  const months = statementMonthShift(settings);
  const shifted = (value: string, label: string) => shiftStatementDate(value, months, settings.preserveMonthEnd, label);
  const reporting = resolveReportingTime(input.reporting, settings);

  const rows = input.rows.map((row, index) => {
    const edit = edits[row.id];
    const time = edit?.time ?? row.time;
    if (time && !statementTime(time)) throw new Error(`Row ${index + 1} needs a valid time.`);
    return {
      ...row, ...edit, flow: edit?.locked && edit.flow ? edit.flow : row.flow, time,
      date: shifted(edit?.date ?? row.date, `Row ${index + 1}`),
      amount: edit?.amount === undefined ? row.amount : amount(edit.amount, `Row ${index + 1} amount`, currency),
      description: (edit?.description ?? row.description).trim().replace(/\s+/g, " "),
    };
  }).sort((a, b) => Number(b.flow === "opening") - Number(a.flow === "opening")
    || a.date.localeCompare(b.date) || (a.time || "00:00").padEnd(8, ":00").localeCompare((b.time || "00:00").padEnd(8, ":00")));
  const movements = rows.filter((row) => row.flow !== "opening");
  if (!movements.length) throw new Error("Add a sample transaction to prepare a statement.");
  const first = movements[0].date;
  const last = movements.at(-1)!.date;
  const [year, month] = last.split("-").map(Number);
  const periodStart = input.profile.periodStart ? shifted(input.profile.periodStart, "Statement start") : `${first.slice(0, 7)}-01`;
  const periodEnd = input.profile.periodEnd ? shifted(input.profile.periodEnd, "Statement end") : new Date(Date.UTC(year, month, 0)).toISOString().slice(0, 10);
  if (periodStart > first || periodEnd < last || periodStart > periodEnd) throw new Error("The statement period must include every transaction date.");
  const profile = { ...input.profile, currency, periodStart, periodEnd };

  const payroll = movements.filter((row) => row.payroll);
  let salaryTarget: bigint | null = null;
  if (settings.salaryMode === "total") salaryTarget = amount(settings.salaryTotal, "Salary paid target", currency);
  if (settings.salaryMode === "payees") {
    if (!/^\d{1,8}$/.test(settings.payeeCount) || BigInt(settings.payeeCount) === zero) throw new Error("Enter a positive whole payee count.");
    salaryTarget = amount(settings.payeeAmount, "Amount per payee", currency) * BigInt(settings.payeeCount);
  }
  if (salaryTarget !== null) setGroupTotal(payroll, salaryTarget, (row) => !row.locked, "proportional", "Salary paid target");
  const paid = sum(payroll.map((row) => row.amount));
  const allowances = optionalAmount(settings.allowances, "Allowances", currency) ?? zero;
  const reimbursements = optionalAmount(settings.reimbursements, "Reimbursements", currency) ?? zero;
  const deductions = optionalAmount(settings.deductions, "Deductions", currency) ?? zero;
  if (!payroll.length && allowances + reimbursements + deductions > zero) throw new Error("Choose the salary pattern to include a payroll breakdown.");
  const base = paid - allowances - reimbursements + deductions;
  if (base < zero) throw new Error("Allowances and reimbursements exceed salary paid plus deductions.");

  const opening = optionalAmount(settings.opening, "Opening balance", currency, true) ?? input.opening;
  const debit = optionalAmount(settings.debit, "Debit target", currency);
  const credit = optionalAmount(settings.credit, "Credit target", currency);
  const closing = optionalAmount(settings.closing, "Closing target", currency, true);
  const debits = movements.filter((row) => row.flow === "debit");
  const credits = movements.filter((row) => row.flow === "credit");
  const setTotal = (side: StatementRow[], target: bigint, label: string) => setGroupTotal(side, target, flexible, settings.strategy, label);
  if (debit !== null) setTotal(debits, debit, "Debit target");
  if (credit !== null) setTotal(credits, credit, "Credit target");
  if (closing !== null) {
    adjustForClosing(debits, credits, closing - (opening + total(credits) - total(debits)), debit, credit, settings.strategy);
  }

  const descriptions = input.descriptions;
  const references = descriptions && allocateDescriptionReferences(input.rows, edits, descriptions.batch);
  let balance = opening;
  const finalRows = rows.map((row, index) => {
    const reference = references?.get(row.id);
    const generated = descriptions && reference && row.flow !== "opening"
      ? ghDescription(descriptions.templates, descriptions.excluded, { ...row, reference, flow: row.flow }, index, descriptions.batch, descriptions.company)
      : null;
    const debit = row.flow === "debit" ? row.amount : zero;
    const credit = row.flow === "credit" ? row.amount : zero;
    balance += credit - debit;
    return { ...row, ...generated, debit, credit, balance };
  });
  const debitTotal = total(debits);
  const creditTotal = total(credits);
  if (closing !== null && balance !== closing) throw new Error("The recalculated transactions did not reach the closing target.");
  if ([opening, balance, debitTotal, creditTotal, base, ...finalRows.map((row) => row.balance)]
    .some((value) => value > maxMoney || value < -maxMoney)) {
    throw new Error("A statement amount exceeds the supported 18 digits before the decimal point.");
  }
  return {
    profile, reporting, rows: finalRows, opening, closing: balance, debitTotal, creditTotal,
    salary: { paid, base, allowances, reimbursements, deductions, rows: payroll.length },
  };
}

export function inputMoney(amount: bigint) {
  return amount < zero ? `-${formatMoney(-amount)}` : formatMoney(amount);
}

export function statementMetadata(snapshot: StatementSnapshot) {
  const { profile, reporting, salary } = snapshot;
  const address = [profile.street, profile.area, profile.digitalAddress, profile.city, profile.region].filter(Boolean).join(", ");
  const money = (value: bigint) => [profile.symbol, formatMoney(value)].filter(Boolean).join(" ");
  return {
    account_holder: profile.holder, address, street: profile.street, area: profile.area, digital_address: profile.digitalAddress,
    city: profile.city, region: profile.region, bank_name: profile.bank, branch: profile.branch,
    account_number: profile.accountNumber, account_type: profile.accountType, currency: profile.currency, currency_symbol: profile.symbol,
    period_start: profile.periodStart, period_end: profile.periodEnd, statement_period: `${profile.periodStart} to ${profile.periodEnd}`,
    reporting_date: reporting.date, reporting_clock: reporting.time, timezone: reporting.timezone,
    reporting_time: `${reporting.date} ${reporting.time} ${reporting.timezone}`,
    opening_balance: money(snapshot.opening), closing_balance: money(snapshot.closing),
    total_debits: money(snapshot.debitTotal), total_credits: money(snapshot.creditTotal),
    salary_paid: money(salary.paid), base_payroll: money(salary.base), allowances: money(salary.allowances),
    reimbursements: money(salary.reimbursements), deductions: money(salary.deductions),
  };
}

export function statementHeader(snapshot: StatementSnapshot) {
  const meta = statementMetadata(snapshot);
  return [
    ["Account holder", meta.account_holder], ["Address", meta.address], ["Bank name", meta.bank_name], ["Branch", meta.branch],
    ["Account number", meta.account_number], ...(snapshot.syntheticTest ? [["Customer number", snapshot.profile.customerNumber], ["Phone", snapshot.profile.phone]] : []), ["Account type", meta.account_type], ["Currency", [meta.currency, meta.currency_symbol].filter(Boolean).join(" ")],
    ["Statement period", meta.statement_period], ["Reporting time", meta.reporting_time],
  ].filter(([, value]) => value);
}

export function statementReference(row: Pick<StatementRow, "description" | "reference">) {
  return row.description.includes(row.reference) ? "" : row.reference;
}

export function statementTotals(snapshot: StatementSnapshot) {
  const meta = statementMetadata(snapshot);
  return [
    ["Opening balance", meta.opening_balance], ["Total debits", meta.total_debits], ["Total credits", meta.total_credits],
    ["Salary paid", meta.salary_paid], ["Closing balance", meta.closing_balance],
    ...(snapshot.salary.allowances + snapshot.salary.reimbursements + snapshot.salary.deductions > zero
      ? [["Base payroll", meta.base_payroll], ["Allowances", meta.allowances], ["Reimbursements", meta.reimbursements], ["Deductions", meta.deductions]] : []),
  ];
}
