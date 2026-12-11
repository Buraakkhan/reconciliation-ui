import type { SummaryFileMeta, SummaryRecoResult } from './summaryRecoWorker';

export type {
  PivotStatusRow,
  SummaryFileMeta,
  SummaryNotMatchedRow,
  SummaryRecoResult,
} from './summaryRecoWorker';

let workerInstance: Worker | null = null;
let reqCounter = 0;

interface PendingReq {
  resolve: (val: unknown) => void;
  reject: (err: Error) => void;
}

const pending = new Map<number, PendingReq>();

function getWorker(): Worker {
  if (!workerInstance) {
    workerInstance = new Worker(new URL('./summaryRecoWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerInstance.onmessage = (e: MessageEvent) => {
      const { reqId, type, data, error } = e.data;
      const entry = pending.get(reqId);
      if (!entry) return;
      if (type === 'result') {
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

function callWorker<T>(payload: Record<string, unknown>, transfer?: Transferable[]): Promise<T> {
  const w = getWorker();
  const reqId = ++reqCounter;
  return new Promise<T>((resolve, reject) => {
    pending.set(reqId, { resolve: resolve as (v: unknown) => void, reject });
    if (transfer && transfer.length > 0) {
      w.postMessage({ ...payload, reqId }, transfer);
    } else {
      w.postMessage({ ...payload, reqId });
    }
  });
}

export function summaryWorkerClear(): Promise<boolean> {
  return callWorker<boolean>({ type: 'clearFiles' });
}

export function summaryWorkerParseFile(
  id: string,
  fileName: string,
  buffer: ArrayBuffer
): Promise<SummaryFileMeta> {
  return callWorker<SummaryFileMeta>({ type: 'parseFile', id, fileName, buffer }, [buffer]);
}

export function summaryWorkerRun(id: string, fileName: string): Promise<SummaryRecoResult> {
  return callWorker<SummaryRecoResult>({ type: 'runSummary', id, fileName });
}
