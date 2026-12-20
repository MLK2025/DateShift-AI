export type DocumentSession = { original: File; working: File };
export type SessionPreview = { blob: Blob; fileName: string };
export type ContinueWithDocument = (preview: SessionPreview) => void;
export type WorkingPreview =
  | { status: "idle" }
  | { status: "pending" }
  | { status: "error"; message: string }
  | { status: "ready"; preview: SessionPreview; fromActiveFile: boolean };
export type ReportWorkingPreview = (state: WorkingPreview) => void;

export function workingPreview(enabled: boolean, current: SessionPreview | null, error = "", fromActiveFile = true): WorkingPreview {
  if (!enabled) return { status: "idle" };
  if (error) return { status: "error", message: error };
  return current ? { status: "ready", preview: current, fromActiveFile } : { status: "pending" };
}

export function documentKind(name: string): "docx" | "pdf" | null {
  if (/\.docx$/i.test(name)) return "docx";
  if (/\.pdf$/i.test(name)) return "pdf";
  return null;
}

export function newDocumentSession(file: File): DocumentSession {
  return { original: file, working: file };
}

export function carryPreparedDocument(session: DocumentSession | null, preview: SessionPreview): DocumentSession {
  const file = new File([preview.blob], preview.fileName, { type: preview.blob.type });
  return { original: session?.original ?? file, working: file };
}
