import type { ChannelName, ChannelSummary } from './reconcile';

export interface WorkerChannelFileMeta {
  id: string;
  channel: ChannelName;
  fileName: string;
  rowCount: number;
  colCount: number;
  headers: string[];
  alreadyReconciled: boolean;
}

export interface WorkerCombinedFileMeta {
  id: string;
  fileName: string;
  sheetNames: string[];
  hasAllChannels: boolean;
  missingChannels: string[];
  headersByChannel: Record<ChannelName, string[]>;
  rowCountsByChannel: Record<ChannelName, number>;
  colCountsByChannel: Record<ChannelName, number>;
  alreadyReconciledChannels: ChannelName[];
}

export interface WorkerReconciliationResult {
  sqsFileName: string;
  rezoFileName: string;
  totalSqsRows: number;
  totalRezoRows: number;
  totalFound: number;
  totalNotFound: number;
  totalFalseCells: number;
  totalMatchedRows: number;
  totalMismatchRows: number;
  channels: Record<ChannelName, ChannelSummary>;
}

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
    workerInstance = new Worker(new URL('./reconcileWorker.ts', import.meta.url), {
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

export function workerClearFiles(): Promise<boolean> {
  return callWorker<boolean>({ type: 'clearFiles' });
}

export function workerParseChannelFile(
  id: string,
  channel: ChannelName,
  fileName: string,
  buffer: ArrayBuffer
): Promise<WorkerChannelFileMeta> {
  return callWorker<WorkerChannelFileMeta>(
    { type: 'parseChannelFile', id, channel, fileName, buffer },
    [buffer]
  );
}

export function workerParseCombinedFile(
  id: string,
  fileName: string,
  buffer: ArrayBuffer
): Promise<WorkerCombinedFileMeta> {
  return callWorker<WorkerCombinedFileMeta>(
    { type: 'parseCombinedFile', id, fileName, buffer },
    [buffer]
  );
}

export function workerGetAvailableMonths(params: {
  mode: 'separate' | 'combined';
  sqsIds: Record<string, string>;
  rezoIds: Record<string, string>;
  sqsMonthCol: string;
  rezoMonthCol: string;
  activeChannels: ChannelName[];
}): Promise<string[]> {
  return callWorker<string[]>({ type: 'getAvailableMonths', ...params });
}

export function workerRunReconciliation(
  params: {
    mode: 'separate' | 'combined';
    sqsIds: Record<string, string>;
    rezoIds: Record<string, string>;
    sqsFileName: string;
    rezoFileName: string;
    sqsMonthCol: string;
    rezoMonthCol: string;
    selectedMonths?: string[];
    activeChannels: ChannelName[];
  },
  onProgress?: (msg: string) => void
): Promise<WorkerReconciliationResult> {
  return callWorker<WorkerReconciliationResult>(
    { type: 'runReconciliation', ...params },
    undefined,
    onProgress
  );
}

export function workerExportReconciledSqs(
  params: {
    mode: 'separate' | 'combined';
    sqsIds: Record<string, string>;
    rezoIds: Record<string, string>;
    sqsMonthCol: string;
    rezoMonthCol: string;
    selectedMonths?: string[];
    activeChannels: ChannelName[];
  },
  onProgress?: (msg: string) => void
): Promise<ArrayBuffer> {
  return callWorker<ArrayBuffer>(
    { type: 'exportReconciledSqs', ...params },
    undefined,
    onProgress
  );
}

export function workerExportFilteredRezo(
  params: {
    mode: 'separate' | 'combined';
    rezoIds: Record<string, string>;
    rezoMonthCol: string;
    selectedMonths?: string[];
    activeChannels: ChannelName[];
  },
  onProgress?: (msg: string) => void
): Promise<ArrayBuffer> {
  return callWorker<ArrayBuffer>(
    { type: 'exportFilteredRezo', ...params },
    undefined,
    onProgress
  );
}
