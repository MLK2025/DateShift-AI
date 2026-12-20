import assert from "node:assert/strict";
import test from "node:test";
import { ghCatalog, ghDescription, ghCategoryKey, validGhTemplate, type GhTemplate } from "../app/lib/ghana-descriptions";
import { initialProfile, initialStatementSettings, prepareSampleStatement, type StatementRow } from "../app/lib/sample-statement";

const row = (id: string, amount: number, flow: "debit" | "credit", payroll = false, locked = false): StatementRow =>
  ({ id, amount: BigInt(amount), flow, payroll, locked, time: "", date: "2026-01-31", reference: id, category: payroll ? "Payroll" : flow, description: id });

const input = {
  profile: initialProfile, reporting: { date: "2026-02-01", time: "10:30:17", timezone: "Africa/Accra" },
  opening: BigInt(100), edits: {},
  rows: [
    row("p1", 4000, "credit", true, true),
    row("p2", 3000, "credit", true),
    row("p3", 3000, "credit", true),
    row("c1", 1000, "credit", false, true),
    row("c2", 1000, "credit"),
    row("d1", 400, "debit", false, true),
    row("d2", 400, "debit"),
  ],
};

test("salary remainders, hard targets, and payroll breakdown reconcile in one snapshot", () => {
  const snapshot = prepareSampleStatement({
    ...input,
    settings: { ...initialStatementSettings, salaryMode: "total", salaryTotal: "100.01",
      debit: "12.01", credit: "135.00", closing: "123.99", allowances: "2.03", reimbursements: "3.02", deductions: "1.01" },
  });
  assert.deepEqual(snapshot.rows.map(({ amount }) => amount), [BigInt(4000), BigInt(3001), BigInt(3000), BigInt(1000), BigInt(2499), BigInt(400), BigInt(801)]);
  assert.deepEqual(snapshot.salary, { paid: BigInt(10001), base: BigInt(9597), allowances: BigInt(203), reimbursements: BigInt(302), deductions: BigInt(101), rows: 3 });
  assert.equal(snapshot.closing, BigInt(12399));
  assert.equal(input.rows[1].amount, BigInt(3000));
});

test("per-payee multiplication and closing balance stay exact above the safe integer range", () => {
  const snapshot = prepareSampleStatement({
    ...input,
    edits: { c2: { locked: true, amount: "109.13" } },
    settings: { ...initialStatementSettings, salaryMode: "payees", payeeAmount: "90071992547409.93", payeeCount: "3",
      closing: "270215977642340.90", strategy: "last" },
  });
  assert.equal(snapshot.salary.paid, BigInt("27021597764222979"));
  assert.equal(snapshot.rows.find(({ id }) => id === "c2")?.credit, BigInt(10913));
  assert.equal(snapshot.closing, BigInt("27021597764234090"));
  assert.equal(snapshot.rows.at(-1)?.balance, snapshot.closing);
});

test("a closing target adjusts both sides exactly, in either direction, without changing locked rows or payroll", () => {
  for (const strategy of ["proportional", "equal", "last"] as const) {
    for (const [closing, credit, debit] of [["120.01", 12351, 450], ["105.99", 11650, 1151]] as const) {
      const snapshot = prepareSampleStatement({ ...input, settings: { ...initialStatementSettings, closing, strategy } });
      assert.equal(snapshot.creditTotal, BigInt(credit));
      assert.equal(snapshot.debitTotal, BigInt(debit));
      assert.equal(snapshot.closing, snapshot.opening + snapshot.creditTotal - snapshot.debitTotal);
      assert.equal(snapshot.rows.at(-1)?.balance, snapshot.closing);
      for (const { id, amount } of input.rows.filter(({ locked, payroll }) => locked || payroll)) {
        assert.equal(snapshot.rows.find((entry) => entry.id === id)?.amount, amount);
      }
    }
  }
});

test("a closing target respects fixed side totals and caps reductions without making amounts negative", () => {
  const run = (settings: Partial<typeof initialStatementSettings>) =>
    prepareSampleStatement({ ...input, settings: { ...initialStatementSettings, ...settings } });
  const limited = run({ closing: "150.00" });
  assert.equal(limited.debitTotal, BigInt(400));
  assert.equal(limited.creditTotal, BigInt(15300));
  const creditFixed = run({ credit: "120.00", closing: "116.00" });
  assert.equal(creditFixed.creditTotal, BigInt(12000));
  assert.equal(creditFixed.debitTotal, BigInt(500));
  const unchanged = run({ closing: "113.00" });
  assert.equal(unchanged.creditTotal, BigInt(12000));
  assert.equal(unchanged.debitTotal, BigInt(800));
  assert.throws(() => run({ credit: "120.00", closing: "130.00" }), /closing target cannot be reached/i);
  const last = prepareSampleStatement({
    ...input, rows: [row("credit", 1000, "credit"), row("debit", 1000, "debit"), row("final-debit", 10, "debit")],
    settings: { ...initialStatementSettings, closing: "5.90", strategy: "last" },
  });
  assert.deepEqual(last.rows.map(({ amount }) => amount), [BigInt(1490), BigInt(1000), BigInt(0)]);
  assert.equal(last.closing, BigInt(590));
});

test("reports conflicts and respects locked rows when equal debits reach zero", () => {
  assert.throws(() => prepareSampleStatement({ ...input, settings: {
    ...initialStatementSettings, salaryMode: "total", salaryTotal: "39.99",
  } }), /salary paid target.*below.*40\.00/i);
  assert.throws(() => prepareSampleStatement({ ...input, settings: {
    ...initialStatementSettings, debit: "10.00", credit: "130.00", closing: "120.99",
  } }), /conflict with the closing target/);
  const rows = [row("small", 1, "debit"), row("large", 15, "debit"), row("locked", 2, "debit", false, true)];
  const snapshot = prepareSampleStatement({ ...input, rows, settings: { ...initialStatementSettings, debit: "0.05", strategy: "equal" } });
  assert.deepEqual(snapshot.rows.map(({ amount }) => amount), [BigInt(0), BigInt(3), BigInt(2)]);
  assert.throws(() => prepareSampleStatement({ ...input, rows: [rows[1], rows[0], rows[2]],
    settings: { ...initialStatementSettings, debit: "0.05", strategy: "last" } }), /negative amount on the final unlocked row/);
});

test("locked figures keep their direction and chronology uses shifted dates and edited times", () => {
  const snapshot = prepareSampleStatement({
    ...input, rows: [row("edited", 101, "credit"), row("prior", 20, "credit")],
    edits: { edited: { locked: true, flow: "debit", amount: "1.01", time: "15:22:33" }, prior: { time: "15:10" } },
    settings: { ...initialStatementSettings, shiftMonths: "1" },
  });
  assert.deepEqual(snapshot.rows.map(({ id, date, time, balance }) => [id, date, time, balance]), [
    ["prior", "2026-02-28", "15:10", BigInt(120)], ["edited", "2026-02-28", "15:22:33", BigInt(19)],
  ]);
  assert.deepEqual(snapshot.reporting, { date: "2026-03-01", time: "10:30:17", timezone: "Africa/Accra" });
});

test("GH_BANKING filters directions and categories and hydrates only synthetic tokens", () => {
  const custom: GhTemplate = {
    id: "custom-1", enabled: true, category: "Interbank", flow: "debit",
    text: "GIP Outward Ref: {reference} {date} {month} {account} {msisdn} {party}",
  };
  const debit = { flow: "debit", payroll: false, date: "2026-02-28", reference: "TX007" } as const;
  const generated = ghDescription([custom, ...ghCatalog.filter((entry) => entry.flow === "credit")], [], debit, 0, 1, "Demo");
  assert.equal(generated?.category, "Interbank");
  assert.match(generated!.description, /GIP Outward Ref: TX007 2026-02-28 Feb 2026 0000000001 0001000001 Harbour Demo Supply/);
  assert.equal(ghDescription([custom], [ghCategoryKey("debit", "Interbank")], debit, 0, 1, "Demo"), null);
  assert.equal(ghDescription([{ ...custom, enabled: false }], [], debit, 0, 1, "Demo"), null);
  assert.equal(validGhTemplate({ ...custom, text: "{real_account}" }), false);
  assert.equal(validGhTemplate({ ...custom, text: "{reference" }), false);
  const salaried = ghDescription(ghCatalog, [], { ...debit, flow: "credit", payroll: true }, 1, 1, "Demo");
  assert.equal(salaried?.category, "Payroll");
  assert.match(salaried!.description, /Demo/);
});

test("assigns unique references to generated descriptions with repeated, blank, or conflicting source codes", () => {
  const templates: GhTemplate[] = [
    { id: "credit", flow: "credit", category: "Interest", text: "Interest Capitalization {month}", enabled: true },
    { id: "debit", flow: "debit", category: "Fee", text: "Card service fee {reference}", enabled: true },
  ];
  const rows = [
    { ...row("c1", 500, "credit"), reference: "DUPLICATE" },
    { ...row("d1", 100, "debit"), reference: "DUPLICATE" },
    { ...row("c2", 300, "credit"), reference: "" },
    { ...row("manual", 100, "debit"), reference: "txn020001" },
  ];
  const generate = (batch: number) => prepareSampleStatement({ ...input, rows,
    edits: { manual: { description: "Reviewed code TXN020002" }, d1: { date: "2026-01-01" } },
    settings: initialStatementSettings,
    descriptions: { templates, excluded: [], company: "Demo", batch },
  });
  const { rows: generated } = generate(1);
  assert.equal(generated[0].id, "d1");
  assert.deepEqual(generated.map(({ reference }) => reference), ["TXN020004", "TXN020003", "TXN020005", "txn020001"]);
  assert.equal(generated.at(-1)?.description, "Reviewed code TXN020002");
  for (const { description, reference } of generated.slice(0, -1)) {
    assert.equal(description.split(reference).length, 2);
    assert.ok(description.endsWith(reference));
  }
  assert.equal(new Set([...generated.slice(0, -1), ...generate(2).rows.slice(0, -1)].map(({ reference }) => reference)).size, 6);
});
