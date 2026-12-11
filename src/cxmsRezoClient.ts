import type { CxmsRezoFileMeta, CxmsRezoResult } from './cxmsRezoWorker';

export type { CxmsRezoFileMeta, CxmsRezoIssueRow, CxmsRezoResult } from './cxmsRezoWorker';

let workerInstance: Worker | null = null;
let reqCounter = 0;

interface PendingReq {
  resolve: (val: unknown) => void;
  reject: (err: Error) => void;
  onProgress?: (msg: string) => void;
}

const pending = new Map<number, PendingReq>();

function getWorker(): Worker {
  if (!workerInstance) {
    workerInstance = new Worker(new URL('./cxmsRezoWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerInstance.onmessage = (e: MessageEvent) => {
      const { reqId, type, data, message, error } = e.data;
      const entry = pending.get(reqId);
      if (!entry) return;
      if (type === 'progress') {
        entry.onProgress?.(message);
      } else if (type === 'result') {
        pending.delete(reqId);
        entry.resolve(data);
      } else if (type === 'error') {
        pending.delete(reqId);
        entry.reject(new Error(error || 'Worker error'));
      }
    };
    workerInstance.onerror = (err) => {
      for (const [, entry] of pending.entries()) {
        entry.reject(new Error(err.message || 'Worker crashed'));
      }
      pending.clear();
    };
  }
  return workerInstance;
}

function callWorker<T>(
  payload: Record<string, unknown>,
  transfer?: Transferable[],
  onProgress?: (msg: string) => void
): Promise<T> {
  const w = getWorker();
  const reqId = ++reqCounter;
  return new Promise<T>((resolve, reject) => {
    pending.set(reqId, {
      resolve: resolve as (v: unknown) => void,
      reject,
      onProgress,
    });
    if (transfer && transfer.length > 0) {
      w.postMessage({ ...payload, reqId }, transfer);
    } else {
      w.postMessage({ ...payload, reqId });
    }
  });
}

export function cxmsWorkerClear(): Promise<boolean> {
  return callWorker<boolean>({ type: 'clearFiles' });
}

export function cxmsWorkerParseFile(
  id: string,
  fileName: string,
  buffer: ArrayBuffer
): Promise<CxmsRezoFileMeta> {
  return callWorker<CxmsRezoFileMeta>(
    { type: 'parseFile', id, fileName, buffer },
    [buffer]
  );
}

export function cxmsWorkerRunReco(
  params: {
    cxmsId: string;
    rezoId: string;
    cxmsFileName: string;
    rezoFileName: string;
  },
  onProgress?: (msg: string) => void
): Promise<CxmsRezoResult> {
  return callWorker<CxmsRezoResult>(
    { type: 'runReco', ...params },
    undefined,
    onProgress
  );
}

export function cxmsWorkerExportWorkbook(
  params: { cxmsId: string; rezoId: string },
  onProgress?: (msg: string) => void
): Promise<ArrayBuffer> {
  return callWorker<ArrayBuffer>(
    { type: 'exportWorkbook', ...params },
    undefined,
    onProgress
  );
}
