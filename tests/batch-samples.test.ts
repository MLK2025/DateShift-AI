import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { dirname, join, sep } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import { batchSampleFileName, exportBatchSample, generateBatchSamples } from "../app/lib/batch-samples";
import { formatMoney } from "../app/lib/ledger";

const require = createRequire(import.meta.url);
const root = dirname(require.resolve("mammoth/package.json"));
Object.assign(globalThis, require(require.resolve("@xmldom/xmldom", { paths: [root] })));

const input = {
  labels: "Demo A\nDemo B\nDemo C\nDemo D",
  minimum: "100.00", maximum: "100.03", id: "TEST123456", now: new Date("2026-03-01T23:59:58Z"), seed: 492,
};

test("batch test profiles reconcile exactly, including a range of adjacent minor units", () => {
  const batch = generateBatchSamples(input);
  const snapshots = batch.items.map((item) => item.snapshot);
  assert.deepEqual(snapshots.map((snapshot) => snapshot.closing).sort(), ["10000", "10001", "10002", "10003"].map(BigInt));
  for (const get of [
    (snapshot: typeof snapshots[number]) => snapshot.opening,
    (snapshot: typeof snapshots[number]) => snapshot.debitTotal,
    (snapshot: typeof snapshots[number]) => snapshot.creditTotal,
    (snapshot: typeof snapshots[number]) => snapshot.profile.accountNumber,
    (snapshot: typeof snapshots[number]) => snapshot.profile.customerNumber,
    (snapshot: typeof snapshots[number]) => snapshot.profile.phone,
    (snapshot: typeof snapshots[number]) => `${snapshot.reporting.date} ${snapshot.reporting.time}`,
  ]) assert.equal(new Set(snapshots.map((snapshot) => get(snapshot))).size, snapshots.length);
  for (const snapshot of snapshots) {
    assert.equal(snapshot.syntheticTest, true);
    assert.match(snapshot.profile.holder, /^TEST PROFILE - /);
    assert.equal(snapshot.profile.bank, "FICTIONAL TEST INSTITUTION");
    for (const identifier of [snapshot.profile.accountNumber, snapshot.profile.customerNumber, snapshot.profile.phone]) assert.match(identifier, /^TEST-/);
    assert.ok(snapshot.rows.every((row) => row.description.startsWith("Synthetic test ") && row.reference.startsWith("TEST-")));
    let balance = snapshot.opening;
    for (const row of snapshot.rows) {
      balance += row.credit - row.debit;
      assert.equal(row.balance, balance);
      assert.ok(balance >= BigInt(0));
    }
    assert.equal(balance, snapshot.closing);
    assert.equal(snapshot.opening + snapshot.creditTotal - snapshot.debitTotal, snapshot.closing);
  }
});

test("batch ranges validate and an omitted maximum supplies a bounded unique range", () => {
  assert.throws(() => generateBatchSamples({ ...input, maximum: "100.02" }), /Increase the balance range/);
  assert.throws(() => generateBatchSamples({ ...input, minimum: "-1" }), /nonnegative/);
  assert.throws(() => generateBatchSamples({ ...input, labels: Array.from({ length: 51 }, (_, i) => `Test ${i}`).join("\n") }), /1–50/);
  const batch = generateBatchSamples({ ...input, minimum: "0.00", maximum: "" });
  assert.equal(batch.maximum, BigInt(100000));
  assert.ok(batch.items.every(({ snapshot }) => snapshot.closing >= batch.minimum && snapshot.closing <= batch.maximum));
  assert.equal(new Set(batch.items.map(({ snapshot }) => snapshot.closing)).size, batch.items.length);
  assert.match(batchSampleFileName(batch.items[0], "docx"), /^TEST-TEST123456-001-Demo-A-SAMPLE\.docx$/);
});

test("reporting timestamps stay unique on the same day and never pass 17:00 GMT", () => {
  const labels = Array.from({ length: 50 }, (_, index) => `Demo ${index + 1}`).join("\n");
  for (const clock of ["00:00:00", "12:30:15", "16:59:45", "17:00:00", "23:59:59"]) {
    const batch = generateBatchSamples({
      ...input, labels, maximum: "110.00", now: new Date(`2026-03-01T${clock}Z`),
    });
    const timestamps = batch.items.map(({ snapshot }) => snapshot.reporting);
    assert.equal(new Set(timestamps.map(({ time }) => time)).size, 50);
    assert.ok(timestamps.every(({ date, time, timezone }) => date === "2026-03-01" && time <= "17:00:00" && timezone === "GMT"));
    if (clock >= "16:59:45") assert.equal(timestamps.at(-1)?.time, "17:00:00");
  }
});

test("scanned batch files use PDF extensions and retain their visible sample designation", () => {
  const item = generateBatchSamples(input).items[0];
  assert.match(batchSampleFileName(item, "scanned-pdf"), /^TEST-TEST123456-001-Demo-A-scanned-SAMPLE\.pdf$/);
});

test("batch exports visibly identify test data and include the fictional fields and exact totals", async () => {
  const item = generateBatchSamples(input).items[0];
  const { snapshot } = item;
  const word = await exportBatchSample(item, "docx");
  const zip = await JSZip.loadAsync(await word.blob.arrayBuffer());
  const xml = await zip.file("word/document.xml")!.async("string");
  const text = new DOMParser().parseFromString(xml, "application/xml").documentElement!.textContent ?? "";
  const values = ["SAMPLE - SYNTHETIC TEST DATA", snapshot.profile.holder, snapshot.profile.bank,
    snapshot.profile.accountNumber, snapshot.profile.customerNumber, snapshot.profile.phone,
    `${snapshot.reporting.date} ${snapshot.reporting.time} GMT`, formatMoney(snapshot.closing), formatMoney(snapshot.creditTotal), formatMoney(snapshot.debitTotal)];
  for (const value of values) assert.ok(text.includes(value), `Word includes ${value}`);
  assert.match(await zip.file(/^word\/dateshift-sample-footer\d+\.xml$/)[0].async("string"), />SAMPLE</);

  const pdf = await exportBatchSample(item, "pdf");
  const pdfRoot = dirname(require.resolve("pdfjs-dist/package.json"));
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const task = getDocument({ data: new Uint8Array(await pdf.blob.arrayBuffer()), standardFontDataUrl: join(pdfRoot, "standard_fonts") + sep });
  try {
    const document = await task.promise;
    const pages = [];
    for (let page = 1; page <= document.numPages; page++) {
      const content = (await (await document.getPage(page)).getTextContent()).items.flatMap((item) => "str" in item ? [item.str] : []).join(" ");
      assert.ok(content.includes("SAMPLE - SYNTHETIC TEST DATA"));
      assert.ok(content.includes("SAMPLE"));
      pages.push(content);
    }
    for (const value of values) assert.ok(pages.join(" ").includes(value), `PDF includes ${value}`);
  } finally { await task.destroy(); }
});
