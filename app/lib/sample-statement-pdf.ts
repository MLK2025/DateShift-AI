import { PDFDocument, StandardFonts, rgb, type PDFFont, type PDFPage } from "pdf-lib";
import { formatMoney } from "./ledger";
import { statementHeader, statementReference, statementTotals, type StatementSnapshot } from "./sample-statement";

const pageWidth = 595;
const pageHeight = 842;
const margin = 40;
const width = pageWidth - margin * 2;
const ink = rgb(.11, .16, .25);
const line = rgb(.85, .88, .92);
const pale = rgb(.93, .95, .98);
const mark = rgb(.61, .24, .12);

export async function createSampleStatementPdf(snapshot: StatementSnapshot) {
  const pdf = await PDFDocument.create();
  const title = snapshot.syntheticTest ? "SAMPLE - SYNTHETIC TEST DATA" : "Sample account statement";
  pdf.setTitle(title);
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const positions = [margin, margin + 86, margin + 275, margin + 355, margin + 435, pageWidth - margin];
  let page!: PDFPage;
  let y = 0;
  let pageNumber = 0;
  let canvas: HTMLCanvasElement | undefined;

  function canvasText(text: string, size: number, font: PDFFont) {
    canvas ??= document.createElement("canvas");
    const ctx = canvas.getContext("2d")!;
    ctx.font = `${font === bold ? "bold " : ""}${size}px Arial, sans-serif`;
    return ctx.measureText(text).width;
  }

  function measure(text: string, size: number, font: PDFFont) {
    try { return font.widthOfTextAtSize(text, size); }
    catch { return canvasText(text, size, font); }
  }

  async function draw(text: string, x: number, baseline: number, size: number, font = regular, color = ink) {
    try {
      page.drawText(text, { x, y: baseline, size, font, color });
    } catch {
      // Standard PDF fonts do not cover every currency symbol or personal name.
      // Draw only those lines with the browser's Unicode font fallback.
      const width = canvasText(text, size, font) + 3;
      const height = size * 1.6;
      const scale = 3;
      canvas!.width = Math.ceil(width * scale);
      canvas!.height = Math.ceil(height * scale);
      const ctx = canvas!.getContext("2d")!;
      ctx.scale(scale, scale);
      ctx.fillStyle = "#1c293f";
      ctx.font = `${font === bold ? "bold " : ""}${size}px Arial, sans-serif`;
      ctx.fillText(text, 0, size * 1.15);
      const image = await pdf.embedPng(canvas!.toDataURL("image/png"));
      page.drawImage(image, { x, y: baseline - size * .45, width, height });
    }
  }

  function wrap(text: string, maxWidth: number, size: number, font: PDFFont) {
    const lines: string[] = [];
    let current = "";
    for (const word of text.split(/\s+/)) {
      const joined = current ? `${current} ${word}` : word;
      if (measure(joined, size, font) <= maxWidth) { current = joined; continue; }
      if (current) lines.push(current);
      current = "";
      for (const char of word) {
        if (current && measure(current + char, size, font) > maxWidth) { lines.push(current); current = ""; }
        current += char;
      }
    }
    return [...lines, current];
  }

  async function newPage() {
    page = pdf.addPage([pageWidth, pageHeight]);
    pageNumber++;
    y = pageHeight - 52;
    await draw(title, margin, y, 19, bold, snapshot.syntheticTest ? mark : ink);
    y -= 26;
    await draw("SAMPLE", pageWidth - margin - 48, 25, 12, bold, mark);
    await draw(String(pageNumber), margin, 25, 9);
  }

  async function tableHeader() {
    page.drawRectangle({ x: margin, y: y - 18, width, height: 22, color: pale });
    for (const [index, label] of ["Date and time", "Description and reference", "Debit", "Credit", "Balance"].entries()) {
      const x = index < 2 ? positions[index] + 4 : positions[index + 1] - 4 - measure(label, 9, bold);
      await draw(label, x, y - 10, 9, bold);
    }
    y -= 21;
  }

  await newPage();
  for (const [label, value] of [...statementHeader(snapshot), ...statementTotals(snapshot)]) {
    if (y < 82) await newPage();
    const parts = wrap(value, width - 138, 9, regular);
    await draw(label, margin, y, 9, bold);
    for (const part of parts) {
      if (y < 66) await newPage();
      await draw(part, margin + 132, y, 9);
      y -= 13;
    }
  }
  y -= 12;
  if (y < 99) await newPage();
  await tableHeader();
  for (const row of snapshot.rows) {
    const reference = statementReference(row);
    const cells = [
      row.time ? [row.date, row.time] : [row.date],
      [...wrap(row.description, positions[2] - positions[1] - 8, 9, regular), ...(reference ? wrap(reference, positions[2] - positions[1] - 8, 9, regular) : [])],
    ];
    const height = Math.max(...cells.map((column) => column.length)) * 12 + 8;
    if (y - height < 52) {
      await newPage();
      await tableHeader();
    }
    for (const [index, column] of cells.entries()) {
      for (const [part, text] of column.entries()) await draw(text, positions[index] + 4, y - 12 * (part + 1), 9);
    }
    const numbers = [row.debit ? formatMoney(row.debit) : "", row.credit ? formatMoney(row.credit) : "", formatMoney(row.balance)];
    for (const [index, text] of numbers.entries()) {
      const size = measure(text, 9, regular) > 72 ? 9 * 72 / measure(text, 9, regular) : 9;
      await draw(text, positions[index + 3] - 4 - measure(text, size, regular), y - 12, size);
    }
    y -= height;
    page.drawLine({ start: { x: margin, y }, end: { x: pageWidth - margin, y }, thickness: .5, color: line });
  }
  const bytes = await pdf.save();
  return { blob: new Blob([Uint8Array.from(bytes).buffer], { type: "application/pdf" }), fileName: "DateShift-statement-SAMPLE.pdf" };
}
