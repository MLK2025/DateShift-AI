import { PDFDocument, StandardFonts, TextRenderingMode, setTextRenderingMode, type PDFFont, type PDFPage } from "pdf-lib";
import { renderAsync } from "docx-preview";
import html2canvas from "html2canvas";
import { readPositionedWordPreview } from "./positioned-word-preview";
import type { PageProgress } from "./scanned-pdf";
import { positionedTextBoxStyle, positionedTextRunStyle, wordFontKey } from "./word-fonts";

const pxToPoints = 72 / 96;

async function restorePositionedArtwork(word: Blob, surface: HTMLElement, sections: HTMLElement[], fontUrls: string[]) {
  const positioned = await readPositionedWordPreview(word);
  if (!positioned) return sections;
  // The Word preview renderer can group multiple anchored pages into a single
  // section. Use the artwork's page count and carry over the rendered margins.
  const frames = positioned.pages.map((_, index) => sections[index]
    ?? surface.appendChild(sections[sections.length - 1].cloneNode(true) as HTMLElement));
  for (const extra of sections.slice(frames.length)) extra.remove();
  const families = new Map<string, string>();
  const fontStyle = document.createElement("style");
  fontStyle.textContent = positioned.fonts.map((font) => {
    const family = `dateshift-print-${crypto.randomUUID()}`;
    const url = URL.createObjectURL(new Blob([Uint8Array.from(font.bytes).buffer]));
    fontUrls.push(url);
    families.set(wordFontKey(font), family);
    return `@font-face { font-family: ${family}; src: url("${url}"); font-weight: ${font.bold ? 700 : 400}; font-style: ${font.italic ? "italic" : "normal"}; }`;
  }).join("\n");
  surface.appendChild(fontStyle);

  await Promise.all(positioned.pages.map(async (page, index) => {
    const section = frames[index];
    const width = `${page.width}pt`;
    const height = `${page.height}pt`;
    Object.assign(section.style, { position: "relative", overflow: "hidden", width, height, minHeight: height });
    const body = section.querySelector(":scope > article");
    const artwork = document.createElement("div");
    artwork.style.cssText = "position:absolute;inset:0;overflow:hidden";
    const image = document.createElement("img");
    image.src = page.image;
    image.style.cssText = "position:absolute;inset:0;width:100%;height:100%";
    artwork.appendChild(image);
    for (const run of page.text) {
      const box = document.createElement("div");
      Object.assign(box.style, { position: "absolute", whiteSpace: "pre", ...positionedTextBoxStyle(run, families) });
      const text = document.createElement("span");
      Object.assign(text.style, { display: "inline-block", ...positionedTextRunStyle(run) });
      text.textContent = run.text;
      box.appendChild(text);
      artwork.appendChild(box);
    }
    // Replace unsupported anchored drawings while retaining the Word headers and footers.
    if (body) body.replaceWith(artwork);
    else section.prepend(artwork);
    for (const margin of section.querySelectorAll<HTMLElement>(":scope > header, :scope > footer")) margin.style.zIndex = "1";
    await image.decode();
  }));
  return frames;
}

function addSearchableText(page: PDFPage, section: HTMLElement, font: PDFFont) {
  const origin = section.getBoundingClientRect();
  const walker = document.createTreeWalker(section, NodeFilter.SHOW_TEXT);
  const range = document.createRange();
  page.pushOperators(setTextRenderingMode(TextRenderingMode.Invisible));
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const value = node.textContent ?? "";
    for (const match of value.matchAll(/\S+/gu)) {
      const text = match[0];
      try { font.encodeText(text); } catch { continue; } // The page image still contains the complete original text.
      range.setStart(node, match.index);
      range.setEnd(node, match.index + text.length);
      const box = range.getBoundingClientRect();
      if (box.width < 1 || box.height < 1 || box.left >= origin.right || box.top >= origin.bottom || box.right <= origin.left) continue;
      const size = Math.min(box.height * .8 * pxToPoints, box.width * pxToPoints / font.widthOfTextAtSize(text, 1));
      if (size > 0) page.drawText(text, {
        x: (box.left - origin.left) * pxToPoints,
        y: page.getHeight() - (box.bottom - origin.top) * pxToPoints + size * .18,
        size, font,
      });
    }
  }
  page.pushOperators(setTextRenderingMode(TextRenderingMode.Fill));
}

export async function wordToPdf(word: Blob, searchable: boolean, progress?: PageProgress, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const surface = document.createElement("div");
  const className = "dateshift-pdf-word";
  // Stay out of the UI while keeping a real layout for the page renderer.
  surface.style.cssText = "position:absolute;left:-10000px;top:0;pointer-events:none;z-index:-1;color:black;background:white";
  surface.setAttribute("aria-hidden", "true");
  surface.inert = true;
  document.body.appendChild(surface);
  const fontUrls: string[] = [];
  try {
    await renderAsync(word, surface, surface, {
      className, inWrapper: false, breakPages: true, ignoreLastRenderedPageBreak: false,
      renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true,
      useBase64URL: true, experimental: true,
    });
    // Match Word's default horizontal cell margins without overriding
    // explicit table styles and cell margins in the uploaded document.
    const cellDefaults = document.createElement("style");
    cellDefaults.textContent = `:where(.${className} td) { padding-inline: .08in; }`;
    surface.appendChild(cellDefaults);
    const rendered = Array.from(surface.querySelectorAll<HTMLElement>(`:scope > section.${className}`));
    if (!rendered.length) throw new Error("The Word document has no pages to export.");
    const sections = await restorePositionedArtwork(word, surface, rendered, fontUrls);
    await document.fonts.ready;
    const pdf = await PDFDocument.create();
    pdf.setTitle(searchable ? "Word document" : "Scanned PDF");
    const font = searchable ? await pdf.embedFont(StandardFonts.Helvetica) : null;
    for (const [index, section] of sections.entries()) {
      signal?.throwIfAborted();
      if (!section.style.minHeight) section.style.minHeight = "11in";
      if (!section.style.width) section.style.width = "8.5in";
      // Word pagination can differ from the browser. Keep all rendered
      // content rather than cropping an overflowing table at a fixed height.
      const { width, height } = section.getBoundingClientRect();
      const scale = Math.min(2.6, 3500 / Math.max(width, height), Math.sqrt(7_000_000 / (width * height)));
      const canvas = await html2canvas(section, {
        scale, logging: false, backgroundColor: "#ffffff", allowTaint: false, useCORS: false,
      });
      try {
        signal?.throwIfAborted();
        const image = await pdf.embedPng(canvas.toDataURL("image/png"));
        const page = pdf.addPage([width * pxToPoints, height * pxToPoints]);
        page.drawImage(image, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() });
        if (font) addSearchableText(page, section, font);
      } finally {
        canvas.width = 0;
        canvas.height = 0;
      }
      progress?.(index + 1, sections.length);
    }
    return new Blob([Uint8Array.from(await pdf.save()).buffer], { type: "application/pdf" });
  } finally {
    surface.remove();
    for (const url of fontUrls) URL.revokeObjectURL(url);
  }
}
