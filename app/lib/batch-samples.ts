import { formatMoney, parseMoney } from "./ledger";
import { initialProfile, initialStatementSettings, prepareSampleStatement, type StatementRow, type StatementSnapshot } from "./sample-statement";
import { saveStatementAs, type StatementSaveFormat } from "./statement-save-format";
import type { PageProgress } from "./scanned-pdf";

const zero = BigInt(0);
const one = BigInt(1);
const hundred = BigInt(100);
const maxBalance = BigInt(10_000_000_000);
export const maxBatchProfiles = 50;

export type BatchSample = {
  id: string;
  label: string;
  snapshot: StatementSnapshot;
};

export type BatchSamples = {
  id: string;
  minimum: bigint;
  maximum: bigint;
  items: BatchSample[];
};

type BatchInput = {
  labels: string;
  minimum: string;
  maximum: string;
  id: string;
  now: Date;
  seed: number;
};

function profileLabels(text: string) {
  const labels = text.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  if (!labels.length || labels.length > maxBatchProfiles) throw new Error(`Enter 1–${maxBatchProfiles} test profile labels, one per line.`);
  if (labels.some((label) => label.length > 64 || /[\p{Cc}\p{Cf}]/u.test(label))) throw new Error("Keep each profile label to 64 printable characters.");
  return labels;
}

function balanceAmount(value: string, label: string) {
  const result = parseMoney(value, "GHS");
  if (result === null || result < zero || result > maxBalance) {
    throw new Error(`${label} must be a nonnegative GHS amount up to ${formatMoney(maxBalance)}.`);
  }
  return result;
}

function randomSequence(seed: number) {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    return state;
  };
}

function splitAmount(total: bigint): bigint[] {
  const third = total / BigInt(3);
  return [third, third, total - third - third];
}

export function generateBatchSamples(input: BatchInput): BatchSamples {
  const labels = profileLabels(input.labels);
  const minimum = balanceAmount(input.minimum, "Minimum balance");
  const automaticSpread = minimum / BigInt(4) > BigInt(100_000) ? minimum / BigInt(4) : BigInt(100_000);
  const maximum = input.maximum.trim() ? balanceAmount(input.maximum, "Maximum balance")
    : minimum + automaticSpread > maxBalance ? maxBalance : minimum + automaticSpread;
  const count = BigInt(labels.length);
  const capacity = maximum - minimum + one;
  if (capacity < count) throw new Error("Increase the balance range to allow a different closing balance for every test profile.");
  if (!/^[A-Z0-9]{6,16}$/.test(input.id) || !Number.isFinite(input.now.getTime())) throw new Error("Generate a new test batch.");

  const random = randomSequence(input.seed);
  const ranks = labels.map((_, index) => index);
  for (let index = ranks.length - 1; index > 0; index--) {
    const other = random() % (index + 1);
    [ranks[index], ranks[other]] = [ranks[other], ranks[index]];
  }
  const priorMonth = new Date(Date.UTC(input.now.getUTCFullYear(), input.now.getUTCMonth() - 1, 1));
  const periodStart = priorMonth.toISOString().slice(0, 10);
  const periodEnd = new Date(Date.UTC(priorMonth.getUTCFullYear(), priorMonth.getUTCMonth() + 1, 0)).toISOString().slice(0, 10);
  const reportingDay = input.now.toISOString().slice(0, 10);
  // Leave enough seconds for every test profile before the 17:00 GMT cutoff.
  const latestStart = new Date(`${reportingDay}T17:00:00Z`).getTime() - (labels.length - 1) * 1000;
  const reportingStart = Math.min(input.now.getTime(), latestStart);

  const items = labels.map((label, index): BatchSample => {
    const rank = BigInt(ranks[index]);
    // Assign a separate interval to each rank so no two profiles can share a closing balance.
    const intervalStart = minimum + capacity * rank / count;
    const intervalEnd = minimum + capacity * (rank + one) / count;
    const closing = intervalStart + BigInt(random()) % (intervalEnd - intervalStart);

    // All three totals vary strictly by rank, even if closing balances differ by a cent.
    const opening = minimum / BigInt(4) + hundred * (rank + one);
    const debitTotal = minimum / BigInt(2) + BigInt(200) * (rank + one) + closing - minimum + BigInt(1000);
    const creditTotal = debitTotal + closing - opening;

    const serial = `${input.id}-${String(index + 1).padStart(3, "0")}`;
    const amounts = [...splitAmount(creditTotal), ...splitAmount(debitTotal)];
    const rows = amounts.map((amount, rowIndex): StatementRow => {
      const flow = rowIndex < 3 ? "credit" : "debit";
      const reference = `TEST-${serial}-${rowIndex + 1}`;
      return {
        id: reference, reference, description: `Synthetic test ${flow} ${rowIndex + 1}`,
        category: "Test data", date: `${periodStart.slice(0, 7)}-${String(3 + rowIndex * 4).padStart(2, "0")}`,
        time: "", flow, payroll: false, amount, locked: true,
      };
    });
    const reporting = new Date(reportingStart + index * 1000).toISOString();
    const snapshot = prepareSampleStatement({
      rows, opening, edits: {}, settings: initialStatementSettings,
      profile: {
        ...initialProfile, holder: `TEST PROFILE - ${label}`, bank: "FICTIONAL TEST INSTITUTION",
        branch: "Test environment", accountType: "Synthetic test ledger",
        accountNumber: `TEST-ACCT-${serial}`, customerNumber: `TEST-CUST-${serial}`, phone: `TEST-PHONE-${serial}`,
        periodStart, periodEnd,
      },
      reporting: { date: reporting.slice(0, 10), time: reporting.slice(11, 19), timezone: "GMT" },
    });
    return { id: serial, label, snapshot: { ...snapshot, syntheticTest: true } };
  });
  return { id: input.id, minimum, maximum, items };
}

export function batchSampleFileName(item: BatchSample, format: StatementSaveFormat) {
  const label = item.label.normalize("NFKD").replace(/[^A-Za-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 48);
  const extension = format === "docx" ? "docx" : "pdf";
  return [`TEST-${item.id}`, label, format === "scanned-pdf" ? "scanned" : "", "SAMPLE"].filter(Boolean).join("-") + `.${extension}`;
}

export async function exportBatchSample(item: BatchSample, format: StatementSaveFormat, progress?: PageProgress, signal?: AbortSignal) {
  if (!item.snapshot.syntheticTest) throw new Error("Batch export requires a synthetic test profile.");
  signal?.throwIfAborted();
  const source = format === "docx" ? "docx" : "pdf";
  const native = source === "docx"
    ? await import("./sample-statement-word").then((module) => module.createSampleStatementWord(item.snapshot))
    : await import("./sample-statement-pdf").then((module) => module.createSampleStatementPdf(item.snapshot));
  const output = await saveStatementAs(native, source, format, progress, signal);
  return { ...output, fileName: batchSampleFileName(item, format) };
}
