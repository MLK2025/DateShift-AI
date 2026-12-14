import JSZip from "jszip";
import { cellText, directTextRuns, indexLedgerXml, setLedgerCellText, writeLedgerAmounts } from "./ledger-docx";
import { formatMoney, reconcileLedger } from "./ledger";
import { templateDate } from "./mock-ledger";
import { addSampleFooter } from "./sample-docx-footer";
import { statementHeader, statementMetadata, statementReference, statementTime, statementTotals, type StatementSnapshot } from "./sample-statement";
import { openWordDocument, replaceTextInRuns } from "./word-text";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const docxMime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const zero = BigInt(0);
const escapeXml = (text: string) => text.replace(/[\p{Cc}\uFFFE\uFFFF]|[&<>]/gu, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[char] ?? "");
const paragraph = (text: string, bold = false, size = 20, align = "left") => `<w:p xmlns:w="${word}"><w:pPr><w:spacing w:after="65"/><w:jc w:val="${align}"/></w:pPr><w:r><w:rPr>${bold ? "<w:b/>" : ""}<w:sz w:val="${size}"/></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;

export async function readSampleStatementTemplate(file: File) {
  const { xml } = await openWordDocument(file);
  const { ledger, cashRows } = indexLedgerXml(xml);
  if (cashRows.some(({ description }) => !description)) throw new Error("Choose a Word table with a Description or Narration column.");
  const times = cashRows.map((cells) => {
    const text = cells.time ? cellText(cells.time) : cellText(cells.date);
    const match = text.match(/(?:^|[T ])((?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?)(?=\s|$)/);
    return match && statementTime(match[1]) ? match[1] : "";
  });
  return { ledger, times };
}

type Metadata = ReturnType<typeof statementMetadata>;
const labels: Record<string, keyof Metadata> = {
  "account holder": "account_holder", "account name": "account_holder", "customer name": "account_holder", "business name": "account_holder",
  "address": "address", "street": "street", "area": "area", "suburb": "area", "digital address": "digital_address",
  "city": "city", "region": "region", "bank": "bank_name", "bank name": "bank_name", "branch": "branch", "branch name": "branch",
  "account number": "account_number", "account no": "account_number", "account type": "account_type", "product": "account_type",
  "currency": "currency", "currency code": "currency", "currency symbol": "currency_symbol",
  "statement period": "statement_period", "period": "statement_period", "statement start": "period_start", "statement end": "period_end",
  "reporting time": "reporting_time", "reporting date": "reporting_date", "time zone": "timezone", "timezone": "timezone",
  "salary paid": "salary_paid", "base payroll": "base_payroll", "allowances": "allowances", "reimbursements": "reimbursements", "deductions": "deductions",
};

function bindMetadata(xml: Document, meta: Metadata, applied: Set<keyof Metadata>, skip: Set<Element>) {
  const keyOf = (label: string) => {
    const key = label.trim().toLowerCase().replace(/[.:]+$/, "");
    return Object.hasOwn(labels, key) ? labels[key] : undefined;
  };
  for (const row of Array.from(xml.getElementsByTagNameNS(word, "tr"))) {
    const cells = Array.from(row.getElementsByTagNameNS(word, "tc")).filter((cell) => cell.parentNode === row);
    if (cells.length !== 2 || skip.has(cells[1])) continue;
    const key = keyOf(cellText(cells[0]));
    if (!key) continue;
    setLedgerCellText(cells[1], meta[key]);
    applied.add(key);
  }

  for (const p of Array.from(xml.getElementsByTagNameNS(word, "p"))) {
    let parent = p.parentElement;
    while (parent && !skip.has(parent)) parent = parent.parentElement;
    if (parent) continue;
    const runs = directTextRuns(p);
    let text = "";
    const starts = runs.map((run) => {
      const start = text.length;
      text += run.textContent ?? "";
      return start;
    });
    const placeholders = Array.from(text.matchAll(/\{\{\s*([a-z_]+)\s*\}\}/gi));
    for (const match of placeholders.reverse()) {
      const key = match[1].toLowerCase() as keyof Metadata;
      if (!Object.hasOwn(meta, key)) continue;
      replaceTextInRuns(runs, starts, match.index, match.index + match[0].length, meta[key]);
      applied.add(key);
    }
    if (placeholders.length) continue;
    const inline = /^(\s*[^:]+:\s*)([\s\S]*)$/.exec(text);
    const key = inline && keyOf(inline[1]);
    if (key && inline[2].trim()) {
      replaceTextInRuns(runs, starts, inline[1].length, text.length, meta[key]);
      applied.add(key);
    }
    if (!/^\s*Statement Period\s*:?\s*$/i.test(text)) continue;
    const neighbor = p.nextSibling;
    if (!neighbor || neighbor.nodeType !== 1 || (neighbor as Element).localName !== "p") continue;
    const periodRuns = directTextRuns(neighbor as Element);
    const period = periodRuns.map((run) => run.textContent ?? "").join("");
    if (!/\d.*(?:\s[-–—]\s|\s+to\s+)\d/i.test(period)) continue;
    setLedgerCellText(neighbor as Element, meta.statement_period, { singleRun: true });
    applied.add("statement_period");
  }
}

function appendMissingMetadata(document: Document, snapshot: StatementSnapshot, applied: Set<keyof Metadata>) {
  const body = document.getElementsByTagNameNS(word, "body")[0];
  const extras = [
    ...statementHeader(snapshot),
    ...statementTotals(snapshot).filter(([label]) => !["Opening balance", "Closing balance", "Total debits", "Total credits"].includes(label)),
  ].filter(([label]) => !applied.has(labels[label.toLowerCase()]));
  if (snapshot.profile.symbol && !applied.has("currency_symbol") && applied.has("currency")) extras.push(["Currency symbol", snapshot.profile.symbol]);
  const before = body.firstChild;
  for (const [label, value] of extras) {
    const metadata = new DOMParser().parseFromString(paragraph(`${label}: ${value}`), "application/xml");
    body.insertBefore(document.importNode(metadata.documentElement, true), before);
  }
}

async function populateTemplate(file: File, snapshot: StatementSnapshot) {
  const { zip, xml } = await openWordDocument(file);
  const { document, ledger, cashRows, summaries } = indexLedgerXml(xml);
  if (cashRows.length !== snapshot.rows.length || cashRows.some((row) => !row.description)) {
    throw new Error("The Word template and prepared statement have different transaction rows.");
  }
  const renderedDates = cashRows.map((cells, index) => {
    const row = snapshot.rows[index];
    const date = new Date(`${row.date}T${row.time || "00:00:00"}Z`);
    const style = templateDate(cellText(cells.date));
    const label = style ? style.format(date) : row.date;
    const entry = !cells.time && row.time ? `${label} ${row.time}` : label;
    setLedgerCellText(cells.date, entry);
    for (const control of Array.from(cells.date.getElementsByTagNameNS(word, "date"))) {
      if (control.hasAttributeNS(word, "fullDate")) control.setAttributeNS(word, "w:fullDate", date.toISOString().replace(".000Z", "Z"));
    }
    setLedgerCellText(cells.description!, row.description, { singleRun: true });
    if (cells.reference) setLedgerCellText(cells.reference, row.reference);
    if (cells.time) setLedgerCellText(cells.time, row.time);
    if (cells.valueDate) setLedgerCellText(cells.valueDate, templateDate(cellText(cells.valueDate))?.format(date) ?? label);
    return entry;
  });
  writeLedgerAmounts(document, cashRows, summaries, { ...snapshot, transactions: snapshot.rows }, true, snapshot.profile.currency);
  const meta = {
    ...statementMetadata(snapshot), opening_balance: formatMoney(snapshot.opening), closing_balance: formatMoney(snapshot.closing),
    total_debits: formatMoney(snapshot.debitTotal), total_credits: formatMoney(snapshot.creditTotal),
  };
  const applied = new Set<keyof Metadata>();
  const skip = new Set(cashRows.flatMap((row) => Object.values(row)));
  bindMetadata(document, meta, applied, skip);
  const serializer = new XMLSerializer();
  for (const part of zip.file(/^word\/(?:header|footer)[^/]*\.xml$/i)) {
    const data = new DOMParser().parseFromString(await part.async("string"), "application/xml");
    bindMetadata(data, meta, applied, new Set());
    zip.file(part.name, serializer.serializeToString(data));
  }
  appendMissingMetadata(document, snapshot, applied);
  const updated = indexLedgerXml(serializer.serializeToString(document));
  const totals = reconcileLedger(updated.ledger);
  if (totals.closing !== snapshot.closing || updated.ledger.opening !== snapshot.opening || totals.mismatches !== 0
    || totals.credit !== snapshot.creditTotal || totals.debit !== snapshot.debitTotal
    || (ledger.reportedClosing !== null && updated.ledger.reportedClosing !== snapshot.closing)
    || updated.ledger.transactions.length !== snapshot.rows.length
    || updated.ledger.transactions.some((row, index) => {
      const approved = snapshot.rows[index];
      const cells = updated.cashRows[index];
      return row.date !== renderedDates[index] || row.debit !== approved.debit || row.credit !== approved.credit
        || row.balance !== approved.balance || row.description !== approved.description
        || (cells.time && cellText(cells.time) !== approved.time) || (cells.reference && cellText(cells.reference) !== approved.reference);
    })) throw new Error("The Word template could not retain all approved transactions and balances.");
  return { zip, document };
}

function standaloneWord(snapshot: StatementSnapshot) {
  const zip = new JSZip();
  const ns = "http://schemas.openxmlformats.org/package/2006";
  zip.file("[Content_Types].xml", `<Types xmlns="${ns}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels", `<Relationships xmlns="${ns}/relationships"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`);
  const summary = (values: string[][]) => values.map(([label, value]) => paragraph(`${label}: ${value}`)).join("");
  const widths = [1580, 4000, 1340, 1340, 1340];
  const tableRow = (values: string[], header = false) => `<w:tr><w:trPr><w:cantSplit/>${header ? "<w:tblHeader/>" : ""}</w:trPr>${values.map((value, index) => `<w:tc><w:tcPr><w:tcW w:w="${widths[index]}" w:type="dxa"/>${header ? '<w:shd w:fill="E6EDF5"/>' : ""}</w:tcPr>${paragraph(value, header, 18, index < 2 ? "left" : "right")}</w:tc>`).join("")}</w:tr>`;
  const rows = snapshot.rows.map((row) => tableRow([
    [row.date, row.time].filter(Boolean).join(" "), [row.description, statementReference(row)].filter(Boolean).join(" · "),
    row.debit === zero ? "" : formatMoney(row.debit), row.credit === zero ? "" : formatMoney(row.credit), formatMoney(row.balance),
  ])).join("");
  const grid = widths.map((width) => `<w:gridCol w:w="${width}"/>`).join("");
  const xml = `<w:document xmlns:w="${word}"><w:body>${paragraph("Sample account statement", true, 32)}${summary(statementHeader(snapshot))}
    ${summary(statementTotals(snapshot))}<w:tbl><w:tblPr><w:tblW w:w="9600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>
    ${tableRow(["Date and time", "Description and reference", "Debit", "Credit", "Balance"], true)}${rows}</w:tbl>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="900" w:bottom="900" w:left="1000" w:right="1000" w:footer="475"/></w:sectPr></w:body></w:document>`;
  return { zip, document: new DOMParser().parseFromString(xml, "application/xml") };
}

export async function createSampleStatementWord(snapshot: StatementSnapshot, file?: File) {
  const { zip, document } = file ? await populateTemplate(file, snapshot) : standaloneWord(snapshot);
  await addSampleFooter(zip, document);
  zip.file("word/document.xml", new XMLSerializer().serializeToString(document));
  return {
    blob: await zip.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: docxMime }),
    fileName: `${file ? file.name.replace(/(-SAMPLE)?\.docx$/i, "") : "DateShift-statement"}-SAMPLE.docx`,
  };
}
