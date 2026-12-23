import assert from "node:assert/strict";
import { readFile, stat } from "node:fs/promises";
import test from "node:test";

const clientRoot = new URL("../dist/client/", import.meta.url);
const html = await readFile(new URL("index.html", clientRoot), "utf8");

test("prerenders the DateShift workspace and all tools", () => {
  assert.match(html, /<html\b[^>]*\blang="en"/i);
  assert.match(html, /<title>DateShift — Update dates and balance document figures<\/title>/);
  assert.match(html, /<main\b[^>]*\bclass="app-shell"/);
  assert.match(html, /Add your document/);
  assert.match(html, /aria-label="Live document preview"/);
  assert.match(html, /href="#live-document-preview"/);
  assert.match(html, /Private on-device mode/);
  for (const tool of ["Update dates", "Balance figures", "Dates &amp; figures", "Transactions", "PDF to Word", "Mock transactions", "Edit statement", "Scan document", "Edit scanned text", "Batch samples"]) {
    assert.ok(html.includes(`<b>${tool}</b>`), `The workspace shows the ${tool} tool`);
  }
  assert.doesNotMatch(html, /codex-preview|SkeletonPreview|Your site is taking shape/i);
});

test("serves the prerendered page with valid GitHub Pages asset URLs", async () => {
  const repository = process.env.GITHUB_REPOSITORY?.split("/")[1] ?? "DateShift-AI";
  const basePath = repository.toLowerCase().endsWith(".github.io") ? "/" : `/${repository}/`;
  const tags = html.match(/<(?:script|link)\b[^>]*>/gi) ?? [];
  const assets = new Set(tags.flatMap((tag) => {
    const path = tag.match(/\s(?:src|href)="([^"]*\/_next\/static\/[^"]+)"/)?.[1];
    return path ? [path] : [];
  }));
  assert.ok([...assets].some((path) => path.endsWith(".js")), "The page references its JavaScript");
  assert.ok([...assets].some((path) => path.endsWith(".css")), "The page references its stylesheet");
  for (const path of assets) {
    assert.ok(path.startsWith(`${basePath}_next/static/`), `Incorrect asset base path for ${path}`);
    const file = await stat(new URL(path.slice(basePath.length), clientRoot));
    assert.ok(file.isFile() && file.size > 0, `Missing or empty Pages asset ${path}`);
  }
  assert.equal((await stat(new URL(".nojekyll", clientRoot))).isFile(), true);
});

test("ships OCR worker, engine, language data, and notices with the static build", async () => {
  const root = new URL("ocr/v7/", clientRoot);
  for (const name of ["worker.min.js", "tesseract-core-lstm.js", "tesseract-license.txt", "tesseract-core-license.txt"]) {
    assert.ok((await stat(new URL(name, root))).size > 0, `Missing OCR asset ${name}`);
  }
  const wasm = await readFile(new URL("tesseract-core-lstm.wasm", root));
  assert.deepEqual([...wasm.subarray(0, 4)], [0x00, 0x61, 0x73, 0x6d]);
  const language = await readFile(new URL("eng.traineddata.gz", root));
  assert.deepEqual([...language.subarray(0, 2)], [0x1f, 0x8b]);
});
