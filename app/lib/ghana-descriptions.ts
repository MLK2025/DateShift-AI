import type { MockFlow } from "./mock-transactions";

export const ghCategories = {
  credit: ["Payroll", "Allowance", "Reimbursement", "Wallet", "Interbank", "Cash deposit", "Interest"],
  debit: ["Wallet", "Interbank", "ATM", "POS", "Deduction", "Fee", "Airtime and bills"],
} as const;

export type GhTemplate = {
  id: string;
  flow: MockFlow;
  category: string;
  text: string;
  enabled: boolean;
};

const patterns: Record<MockFlow, Record<string, string[]>> = {
  credit: {
    Payroll: ["GEN STFF SAL {company} {month} {reference}", "SALARIES. {company} {month} {reference}", "GIP Inward {reference} - Salary {company}"],
    Allowance: ["13TH MONTH ADV {company} {reference}", "STFF ALLOWANCE {company} {month} {reference}"],
    Reimbursement: ["REIMB EXP {company} {reference}"],
    Wallet: ["WALLET2BANK MTN {msisdn} {reference}", "CALPAY MTN PUSH TXN. {reference}", "MTNPAP CREDIT {msisdn} {reference}"],
    Interbank: ["GIP IB TRF {party} {reference}", "Instant Transfer to Other Bank {party} {reference}", "CRTR/{account}/{reference}/GIP"],
    "Cash deposit": ["CASH DEP BY {party} {reference}"],
    Interest: ["Interest Capitalization {month}", "Int. Pd:{date}", "CREDIT INTEREST FROM {date}"],
  },
  debit: {
    Wallet: ["BANK2WALLET MTN {msisdn} {reference}", "MTNPAP DEBIT {msisdn} {reference}", "CALPAY MTN PULL TXN. {reference}", "CALPAY MTN TXN. TRANSFER {reference}"],
    Interbank: ["GIP Outward Ref: {reference} {party}", "INSTANT INTER BANK TRANSFER {account} {reference}"],
    ATM: ["ATM CASH WITHDRAWAL {location} {reference}", "ATM OTH BANKCASHWD {location} {reference}"],
    POS: ["POS PURCHASE {merchant} {location} {reference}"],
    Deduction: ["SI PER {party} {reference}", "ELAC {reference} DED", "BANCA {reference} DED", "EMPLE LIFE DED {reference}", "PRUDENTIAL {reference} DED", "Dr for EDUCATION PLAN-[ EDU{serial} ]"],
    Fee: ["E-SERVICE BUNDLE CHARGE {month}", "SAL COMMISSION {month}", "FEE: INSTANT PAY {reference}", "FEE-ATM CASH WTDRWL DOMESTIC {reference}", "HISTORY STATEMENT FEE", "MONTHLY SERVICE CHARGE {month}", "Visa Card Service Charge", "CAL E-BUNDLE CHARGE {month}", "CHARGES TRANSFER {reference}"],
    "Airtime and bills": ["AIRTIME PURCHASE {msisdn} {reference}", "Rent {month}", "Container fee {reference}", "Ticket {reference}"],
  },
};

export const ghCatalog: GhTemplate[] = (["credit", "debit"] as const).flatMap((flow) =>
  Object.entries(patterns[flow]).flatMap(([category, templates]) =>
    templates.map((text, index) => ({ id: `gh-${flow}-${category}-${index}`, flow, category, text, enabled: true })),
  ),
);

export const ghTokens = ["date", "month", "account", "msisdn", "reference", "serial", "company", "party", "location", "merchant"] as const;
export const ghCategoryKey = (flow: MockFlow, category: string) => `${flow}/${category}`;

export function validGhTemplate(template: GhTemplate) {
  return (ghCategories[template.flow] as readonly string[]).includes(template.category)
    && Boolean(template.text.trim()) && template.text.length <= 160
    && Array.from(template.text.matchAll(/\{([^{}]*)\}/g)).every(([, name]) => (ghTokens as readonly string[]).includes(name))
    && !/[{}]/.test(template.text.replace(/\{[^{}]*\}/g, ""));
}

const months = new Intl.DateTimeFormat("en-GH", { month: "short", year: "numeric", timeZone: "UTC" });
const parties = ["Example Trading", "Harbour Demo Supply", "Cedar Test Services", "Meridian Example"];
const locations = ["Accra Central", "Kumasi Adum", "Accra East Legon", "Offsite Airport", "Kumasi Asafo"];
const merchants = ["Example Fuel", "Cedar Supermarket", "Harbour Kitchen", "Meridian Retail", "Demo Payments"];

export function ghDescription(
  templates: GhTemplate[],
  excluded: string[],
  row: { flow: MockFlow; date: string; reference: string; payroll: boolean },
  index: number,
  batch: number,
  company: string,
) {
  const groups = new Map<string, GhTemplate[]>();
  for (const template of templates) {
    if (!template.enabled || template.flow !== row.flow || !validGhTemplate(template)
      || (template.category === "Payroll") !== row.payroll || excluded.includes(ghCategoryKey(template.flow, template.category))) continue;
    const group = groups.get(template.category) ?? [];
    group.push(template);
    groups.set(template.category, group);
  }
  const options = Array.from(groups.values());
  if (!options.length) return null;
  const sequence = index + Math.max(0, batch);
  const group = options[sequence % options.length];
  const selected = group[Math.floor(sequence / options.length) % group.length];
  const serial = String(index + 1).padStart(6, "0");
  const tokens: Record<(typeof ghTokens)[number], string> = {
    date: row.date, month: months.format(new Date(`${row.date}T00:00:00Z`)),
    account: `0000${serial}`, msisdn: `0001${serial}`,
    serial, reference: row.reference, company: company.trim() || "Example Company",
    party: parties[sequence % parties.length], location: locations[sequence % locations.length], merchant: merchants[sequence % merchants.length],
  };
  const description = selected.text.replace(/\{(\w+)\}/g, (_, key: keyof typeof tokens) => tokens[key]).trim();
  return { description: selected.text.includes("{reference}") ? description : `${description} ${row.reference}`.trim(),
    reference: row.reference, category: selected.category };
}
