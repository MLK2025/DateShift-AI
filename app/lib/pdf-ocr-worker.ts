import { createWorker, OEM, PSM } from "tesseract.js";
import type { OcrReader } from "./pdf-ocr";

function whileActive<T>(job: Promise<T>, signal?: AbortSignal) {
  if (!signal) return job;
  let cancel: () => void;
  const abort = new Promise<never>((_, reject) => {
    cancel = () => reject(signal.reason);
    if (signal.aborted) cancel();
    else signal.addEventListener("abort", cancel, { once: true });
  });
  // Promise.any would hide a recognition failure. Cancellation needs to win
  // even if termination leaves the worker's current recognition pending.
  return Promise.race([job, abort]).finally(() => signal.removeEventListener("abort", cancel));
}

export async function createOcrReader(signal?: AbortSignal): Promise<OcrReader> {
  signal?.throwIfAborted();
  const directory = new URL(`${import.meta.env.BASE_URL}ocr/v7/`, window.location.origin);
  let progress: (fraction: number) => void = () => {};
  let rejectWorker: (reason: Error) => void;
  const failure = new Promise<never>((_, reject) => { rejectWorker = reject; });
  const starting = createWorker("eng", OEM.LSTM_ONLY, {
    workerPath: new URL("worker.min.js", directory).href,
    corePath: new URL("tesseract-core-lstm.js", directory).href,
    langPath: directory.href,
    workerBlobURL: false,
    errorHandler: (reason) => rejectWorker(new Error(`OCR engine failed. ${String(reason)}`)),
    logger: (event) => { if (event.status === "recognizing text") progress(event.progress); },
  });
  let worker: Awaited<typeof starting>;
  try {
    worker = await whileActive(Promise.race([starting, failure]), signal);
    await whileActive(worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO, preserve_interword_spaces: "1" }), signal);
  } catch (error) {
    void starting.then((ready) => ready.terminate(), () => {});
    throw error;
  }
  return {
    async recognize(canvas, report, activeSignal, sparse) {
      progress = report;
      try {
        await whileActive(worker.setParameters({ tessedit_pageseg_mode: sparse ? PSM.SPARSE_TEXT : PSM.AUTO }), activeSignal);
        const result = await whileActive(Promise.race([worker.recognize(canvas, {}, { text: false, tsv: true }), failure]), activeSignal);
        return result.data.tsv ?? "";
      } finally {
        progress = () => {};
      }
    },
    close: () => worker.terminate(),
  };
}
