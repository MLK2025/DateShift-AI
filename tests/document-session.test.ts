import assert from "node:assert/strict";
import test from "node:test";
import { carryPreparedDocument, documentKind, newDocumentSession, workingPreview } from "../app/lib/document-session";

test("a session carries the latest prepared bytes and keeps the original across edits and conversions", async () => {
  const original = new File(["original"], "source.PDF", { type: "application/pdf" });
  const start = newDocumentSession(original);
  assert.equal(start.working, original);
  assert.equal(documentKind(original.name), "pdf");
  const edited = carryPreparedDocument(start, { fileName: "source-updated.pdf", blob: new Blob(["updated dates"], { type: original.type }) });
  assert.equal(await edited.working.text(), "updated dates");
  const converted = carryPreparedDocument(edited, { fileName: "source-updated.docx", blob: new Blob(["converted edits"]) });
  assert.equal(documentKind(converted.working.name), "docx");
  assert.equal(converted.original, original);
  assert.equal(await converted.working.text(), "converted edits");
  assert.equal(await converted.original.text(), "original");
  assert.equal(newDocumentSession(converted.original).working, original);
});

test("handoff waits for the current result and blocks invalid previews", () => {
  const saved = { fileName: "working.docx", blob: new Blob(["previous edits"]) };
  assert.deepEqual(workingPreview(false, saved), { status: "idle" });
  assert.deepEqual(workingPreview(true, null), { status: "pending" });
  assert.deepEqual(workingPreview(true, saved, "Invalid balance"), { status: "error", message: "Invalid balance" });
  assert.deepEqual(workingPreview(true, saved), { status: "ready", preview: saved, fromActiveFile: true });
  assert.deepEqual(workingPreview(true, saved, "", false), { status: "ready", preview: saved, fromActiveFile: false });
});
