export type PreviewResult<Request, File> = { request: Request; scope: unknown; file: File };

export function selectLivePreview<Request, File>(result: PreviewResult<Request, File> | null, request: Request | null, scope: unknown) {
  const sameSource = request !== null && result?.scope === scope ? result : null;
  return {
    file: sameSource?.file ?? null,
    current: sameSource && sameSource.request === request ? sameSource.file : null,
  };
}
