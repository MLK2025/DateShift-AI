import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { selectLivePreview } from "../app/lib/live-preview-state.ts";

const pageSource = await readFile(new URL("../app/page.tsx", import.meta.url), "utf8");
const previewSource = await readFile(new URL("../app/docx-preview.tsx", import.meta.url), "utf8");
const liveSource = await readFile(new URL("../app/live-document-preview.tsx", import.meta.url), "utf8");

test("renders and downloads the same prepared DOCX blob", () => {
  assert.match(previewSource, /import\("docx-preview"\)/);
  assert.match(previewSource, /renderAsync\(blob, container, container,/);
  assert.match(liveSource, /<DocxDocumentPreview blob=\{blob\} \/>/);
  assert.match(pageSource, /downloadedDocument : review\.current/);
  assert.match(pageSource, /URL\.createObjectURL\(preparedDocument\.blob\)/);
  assert.doesNotMatch(pageSource, /docx-preview-page|previewSegments|previewText/);
});

test("only the current render can be downloaded, even if the previous draft remains visible", () => {
  const first = () => {};
  const second = () => {};
  const file = new Blob();
  const source = {};
  const completed = { file, request: first, scope: source };
  assert.deepEqual(selectLivePreview(completed, first, source), { file, current: file });
  assert.deepEqual(selectLivePreview(completed, second, source), { file, current: null });
  assert.deepEqual(selectLivePreview(completed, second, {}), { file: null, current: null });
  assert.deepEqual(selectLivePreview(completed, null, source), { file: null, current: null });
});
