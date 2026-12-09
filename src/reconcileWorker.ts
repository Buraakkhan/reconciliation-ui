import * as XLSX from 'xlsx';
import type { ChannelName, ChannelSummary, SampleMonthChannelStats } from './reconcile';

const CHANNELS: readonly ChannelName[] = ['Arena', 'Nexa', 'TV'];
const SQS_EXPECTED_COLS = 23; // A:W
const REZO_COL_AA = 26;
const REZO_COL_AB = 27;
const SQS_COL_K = 10;
const SQS_COL_M = 12;

// In-worker storage so huge WorkBook/WorkSheet objects never cross postMessage
const channelSheets = new Map<string, XLSX.WorkSheet>();
const combinedWorkbooks = new Map<string, XLSX.WorkBook>();

function getCellRaw(ws: XLSX.WorkSheet, r: number, c: number): string | number | boolean | null {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return null;
  return cell.v as string | number | boolean;
}

function getCellDisplay(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return String(cell.w).trim();
  }
  return String(cell.v).trim();
}

function getSheetDimensionsFast(ws: XLSX.WorkSheet): { lastRow: number; lastCol: number } {
  if (!ws['!ref']) return { lastRow: 0, lastCol: 0 };
  const range = XLSX.utils.decode_range(ws['!ref']);

  let maxHeaderCol = 0;
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: 0, c })];
    if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') {
      maxHeaderCol = c + 1;
    }
  }

  let lastRow = range.e.r + 1;
  while (lastRow > 1) {
    const c0 = ws[XLSX.utils.encode_cell({ r: lastRow - 1, c: 0 })];
    if (c0 && c0.v !== undefined && c0.v !== null && c0.v !== '') break;
    lastRow -= 1;
  }

  return {
    lastRow,
    lastCol: maxHeaderCol > 0 ? maxHeaderCol : range.e.c + 1,
  };
}

function getRowHeaders(ws: XLSX.WorkSheet, colCount: number): string[] {
  const headers: string[] = [];
  for (let c = 0; c < colCount; c++) {
    const label = getCellDisplay(ws, 0, c);
    headers.push(label || XLSX.utils.encode_col(c));
  }
  return headers;
}

function detectSampleMonthColumn(headers: string[]): string {
  const normalized = headers.map((h) => h.toLowerCase().replace(/[^a-z0-9]/g, ''));
  const priorityPatterns = [
    'samplemonth',
    'samplingmonth',
    'smplmonth',
    'smplmth',
    'surveymonth',
    'month',
    'mth',
  ];
  for (const pattern of priorityPatterns) {
    const idx = normalized.findIndex((h) => h === pattern || h.includes(pattern));
    if (idx !== -1) return headers[idx];
  }
  return '';
}

function normalizeBlankToNull(val: string | number | boolean | null): string | number | boolean {
  if (val === null || val === undefined || val === '') return 'null';
  return val;
}

function excelEqual(a: string | number | boolean, b: string | number | boolean): boolean {
  if (typeof a === 'string' && typeof b === 'string') {
    return a.toLowerCase() === b.toLowerCase();
  }
  return a === b;
}

function lookupKey(val: string | number | boolean | null): string {
  if (val === null || val === undefined) return '';
  return typeof val === 'string' ? val.toLowerCase() : String(val);
}

function makeValueCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

function resolveSheet(
  mode: 'separate' | 'combined',
  ids: Partial<Record<ChannelName, string>> & { combined?: string },
  ch: ChannelName
): XLSX.WorkSheet | undefined {
  if (mode === 'combined') {
    const wb = ids.combined ? combinedWorkbooks.get(ids.combined) : undefined;
    return wb?.Sheets[ch];
  }
  const sid = ids[ch];
  return sid ? channelSheets.get(sid) : undefined;
}

self.onmessage = (e: MessageEvent) => {
  const msg = e.data;
  const reqId = msg.reqId;

  try {
    if (msg.type === 'clearFiles') {
      channelSheets.clear();
      combinedWorkbooks.clear();
      self.postMessage({ reqId, type: 'result', data: true });
      return;
    }

    if (msg.type === 'parseChannelFile') {
      const { id, channel, fileName, buffer } = msg as {
        id: string;
        channel: ChannelName;
        fileName: string;
        buffer: ArrayBuffer;
      };
      const wb = XLSX.read(buffer, { type: 'array', cellNF: true });
      const ws = wb.Sheets[channel] ?? wb.Sheets[wb.SheetNames[0]];
      if (!ws) throw new Error(`${fileName} mein koi worksheet nahi mili.`);

      channelSheets.set(id, ws);
      const { lastRow, lastCol } = getSheetDimensionsFast(ws);
      const z1 = getCellDisplay(ws, 0, 25);

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          id,
          channel,
          fileName,
          rowCount: Math.max(0, lastRow - 1),
          colCount: lastCol,
          headers: getRowHeaders(ws, lastCol),
          alreadyReconciled: z1.toUpperCase() === 'D',
        },
      });
      return;
    }

    if (msg.type === 'parseCombinedFile') {
      const { id, fileName, buffer } = msg as {
        id: string;
        fileName: string;
        buffer: ArrayBuffer;
      };
      const wb = XLSX.read(buffer, { type: 'array', cellNF: true });
      combinedWorkbooks.set(id, wb);

      const missingChannels: string[] = [];
      const headersByChannel = {} as Record<ChannelName, string[]>;
      const rowCountsByChannel = {} as Record<ChannelName, number>;
      const colCountsByChannel = {} as Record<ChannelName, number>;
      const alreadyReconciledChannels: ChannelName[] = [];

      for (const ch of CHANNELS) {
        const ws = wb.Sheets[ch];
        if (!ws) {
          missingChannels.push(ch);
          headersByChannel[ch] = [];
          rowCountsByChannel[ch] = 0;
          colCountsByChannel[ch] = 0;
          continue;
        }
        const { lastRow, lastCol } = getSheetDimensionsFast(ws);
        rowCountsByChannel[ch] = Math.max(0, lastRow - 1);
        colCountsByChannel[ch] = lastCol;
        headersByChannel[ch] = getRowHeaders(ws, lastCol);
        if (getCellDisplay(ws, 0, 25).toUpperCase() === 'D') {
          alreadyReconciledChannels.push(ch);
        }
      }

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          id,
          fileName,
          sheetNames: wb.SheetNames,
          hasAllChannels: missingChannels.length === 0,
          missingChannels,
          headersByChannel,
          rowCountsByChannel,
          colCountsByChannel,
          alreadyReconciledChannels,
        },
      });
      return;
    }

    if (msg.type === 'getAvailableMonths') {
      const { mode, sqsIds, rezoIds, sqsMonthCol, rezoMonthCol, activeChannels } = msg;
      const monthsSet = new Set<string>();
      for (const ch of activeChannels as ChannelName[]) {
        const wsS = resolveSheet(mode, sqsIds, ch);
        if (wsS) {
          const dimS = getSheetDimensionsFast(wsS);
          const headersS = getRowHeaders(wsS, dimS.lastCol);
          const colNameS = sqsMonthCol || detectSampleMonthColumn(headersS);
          const colIdxS = colNameS ? headersS.indexOf(colNameS) : -1;
          if (colIdxS >= 0) {
            for (let r = 1; r < dimS.lastRow; r++) {
              monthsSet.add(getCellDisplay(wsS, r, colIdxS) || '(Blank)');
            }
          }
        }
        const wsR = resolveSheet(mode, rezoIds, ch);
        if (wsR) {
          const dimR = getSheetDimensionsFast(wsR);
          const headersR = getRowHeaders(wsR, dimR.lastCol);
          const colNameR = rezoMonthCol || detectSampleMonthColumn(headersR);
          const colIdxR = colNameR ? headersR.indexOf(colNameR) : -1;
          if (colIdxR >= 0) {
            for (let r = 1; r < dimR.lastRow; r++) {
              monthsSet.add(getCellDisplay(wsR, r, colIdxR) || '(Blank)');
            }
          }
        }
      }
      self.postMessage({ reqId, type: 'result', data: Array.from(monthsSet) });
      return;
    }

    if (msg.type === 'runReconciliation') {
      const {
        mode,
        sqsIds,
        rezoIds,
        sqsFileName,
        rezoFileName,
        sqsMonthCol,
        rezoMonthCol,
        selectedMonths,
        activeChannels,
      } = msg;

      const targetChannels: ChannelName[] =
        activeChannels && activeChannels.length > 0 ? activeChannels : [...CHANNELS];

      const selectedMonthSet =
        selectedMonths !== undefined ? new Set<string>(selectedMonths) : null;
      if (selectedMonthSet && selectedMonthSet.size === 0) {
        throw new Error('Kam se kam ek Sample Month select karein.');
      }

      const channelSummaries = {} as Record<ChannelName, ChannelSummary>;
      let totalSqsRows = 0;
      let totalRezoRows = 0;
      let totalFound = 0;
      let totalNotFound = 0;
      let totalFalseCells = 0;
      let totalMatchedRows = 0;
      let totalMismatchRows = 0;

      for (const ch of CHANNELS) {
        if (!targetChannels.includes(ch)) {
          channelSummaries[ch] = {
            channel: ch,
            sqsTotalRows: 0,
            rezoTotalRows: 0,
            foundCount: 0,
            notFoundCount: 0,
            falseCellsCount: 0,
            col1FalseCount: 0,
            col2FalseCount: 0,
            matchedRowsCount: 0,
            mismatchRowsCount: 0,
            col1Header: 'K',
            col2Header: 'M',
            sqsSampleMonthCol: '',
            rezoSampleMonthCol: '',
            sampleMonthStats: [],
          };
          continue;
        }

        self.postMessage({
          reqId,
          type: 'progress',
          message: `Reconciling ${ch}...`,
        });

        const wsS = resolveSheet(mode, sqsIds, ch);
        const wsR = resolveSheet(mode, rezoIds, ch);
        if (!wsS) throw new Error(`SQS mein sheet '${ch}' nahi mili.`);
        if (!wsR) throw new Error(`Rezo mein sheet '${ch}' nahi mili.`);
        if (getCellDisplay(wsS, 0, 25).toUpperCase() === 'D') {
          throw new Error(
            `Macro SQS par pehle hi chal chuka hai (sheet ${ch}, Z1 = D). Original SQS file upload karein.`
          );
        }

        const dimS = getSheetDimensionsFast(wsS);
        const dimR = getSheetDimensionsFast(wsR);

        if (dimS.lastRow < 2) {
          throw new Error(`Sheet ${ch} (SQS) mein data nahi mila.`);
        }
        if (dimS.lastCol !== SQS_EXPECTED_COLS) {
          throw new Error(
            `Sheet ${ch} (SQS) mein data ${dimS.lastCol} columns tak hai, macro ko ${SQS_EXPECTED_COLS} (A:W) chahiye. Layout badla hoga.`
          );
        }

        const sqsHeaders = getRowHeaders(wsS, dimS.lastCol);
        const rezoHeaders = getRowHeaders(wsR, dimR.lastCol);
        const sqsMonthColName = sqsMonthCol || detectSampleMonthColumn(sqsHeaders);
        const rezoMonthColName = rezoMonthCol || detectSampleMonthColumn(rezoHeaders);
        const sqsMonthColIdx = sqsMonthColName ? sqsHeaders.indexOf(sqsMonthColName) : -1;
        const rezoMonthColIdx = rezoMonthColName ? rezoHeaders.indexOf(rezoMonthColName) : -1;

        // 1) Fast Rezo scan (only Col A, AA, AB, and SampleMonth)
        const rezoMap = new Map<
          string,
          { aa: string | number | boolean; ab: string | number | boolean }
        >();
        const rezoMonthCounts = new Map<string, number>();
        let rezoTotal = 0;

        for (let r = 1; r < dimR.lastRow; r++) {
          const monthVal =
            rezoMonthColIdx >= 0
              ? getCellDisplay(wsR, r, rezoMonthColIdx) || '(Blank)'
              : 'All';

          if (selectedMonthSet && rezoMonthColIdx >= 0 && !selectedMonthSet.has(monthVal)) {
            continue;
          }

          rezoTotal += 1;
          const kStr = lookupKey(getCellRaw(wsR, r, 0));
          if (!rezoMap.has(kStr)) {
            rezoMap.set(kStr, {
              aa: normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AA)),
              ab: normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AB)),
            });
          }
          rezoMonthCounts.set(monthVal, (rezoMonthCounts.get(monthVal) ?? 0) + 1);
        }

        // 2) Fast SQS scan (only Col A, K, M, and SampleMonth)
        const col1Header = getCellDisplay(wsS, 0, SQS_COL_K) || 'K';
        const col2Header = getCellDisplay(wsS, 0, SQS_COL_M) || 'M';

        let chFound = 0;
        let chNotFound = 0;
        let chFalseCells = 0;
        let chCol1False = 0;
        let chCol2False = 0;
        let chMatchedRows = 0;
        let chMismatchRows = 0;
        let sqsTotal = 0;

        const monthStatsMap = new Map<string, SampleMonthChannelStats>();
        const ensureMonthStat = (m: string): SampleMonthChannelStats => {
          let entry = monthStatsMap.get(m);
          if (!entry) {
            entry = {
              sampleMonth: m,
              sqsCount: 0,
              rezoCount: rezoMonthCounts.get(m) ?? 0,
              difference: 0,
              matchedCount: 0,
              notFoundCount: 0,
              mismatchRowsCount: 0,
              falseCellsCount: 0,
            };
            monthStatsMap.set(m, entry);
          }
          return entry;
        };

        for (const [m, cnt] of rezoMonthCounts.entries()) {
          ensureMonthStat(m).rezoCount = cnt;
        }

        for (let r = 1; r < dimS.lastRow; r++) {
          const sampleMonth =
            sqsMonthColIdx >= 0
              ? getCellDisplay(wsS, r, sqsMonthColIdx) || '(Blank)'
              : 'All';

          if (selectedMonthSet && sqsMonthColIdx >= 0 && !selectedMonthSet.has(sampleMonth)) {
            continue;
          }

          sqsTotal += 1;
          const mStat = ensureMonthStat(sampleMonth);
          mStat.sqsCount += 1;

          const vVal = normalizeBlankToNull(getCellRaw(wsS, r, SQS_COL_K));
          const wVal = normalizeBlankToNull(getCellRaw(wsS, r, SQS_COL_M));
          const kLookup = lookupKey(getCellRaw(wsS, r, 0));
          const rezoHit = rezoMap.get(kLookup);

          if (!rezoHit) {
            chNotFound += 1;
            mStat.notFoundCount += 1;
          } else {
            chFound += 1;
            const m1 = excelEqual(rezoHit.aa, vVal);
            const m2 = excelEqual(rezoHit.ab, wVal);
            if (!m1) chCol1False += 1;
            if (!m2) chCol2False += 1;
            const rowFalse = (!m1 ? 1 : 0) + (!m2 ? 1 : 0);
            chFalseCells += rowFalse;
            mStat.falseCellsCount += rowFalse;

            if (m1 && m2) {
              chMatchedRows += 1;
              mStat.matchedCount += 1;
            } else {
              chMismatchRows += 1;
              mStat.mismatchRowsCount += 1;
            }
          }
        }

        const sampleMonthStats = Array.from(monthStatsMap.values()).map((st) => ({
          ...st,
          difference: st.sqsCount - st.rezoCount,
        }));

        channelSummaries[ch] = {
          channel: ch,
          sqsTotalRows: sqsTotal,
          rezoTotalRows: rezoTotal,
          foundCount: chFound,
          notFoundCount: chNotFound,
          falseCellsCount: chFalseCells,
          col1FalseCount: chCol1False,
          col2FalseCount: chCol2False,
          matchedRowsCount: chMatchedRows,
          mismatchRowsCount: chMismatchRows,
          col1Header,
          col2Header,
          sqsSampleMonthCol: sqsMonthColName,
          rezoSampleMonthCol: rezoMonthColName,
          sampleMonthStats,
        };

        totalSqsRows += sqsTotal;
        totalRezoRows += rezoTotal;
        totalFound += chFound;
        totalNotFound += chNotFound;
        totalFalseCells += chFalseCells;
        totalMatchedRows += chMatchedRows;
        totalMismatchRows += chMismatchRows;
      }

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          sqsFileName,
          rezoFileName,
          totalSqsRows,
          totalRezoRows,
          totalFound,
          totalNotFound,
          totalFalseCells,
          totalMatchedRows,
          totalMismatchRows,
          channels: channelSummaries,
        },
      });
      return;
    }

    if (msg.type === 'exportReconciledSqs') {
      const {
        mode,
        sqsIds,
        rezoIds,
        sqsMonthCol,
        rezoMonthCol,
        selectedMonths,
        activeChannels,
      } = msg;

      const targetChannels: ChannelName[] =
        activeChannels && activeChannels.length > 0 ? activeChannels : [...CHANNELS];
      const selectedMonthSet =
        selectedMonths !== undefined ? new Set<string>(selectedMonths) : null;

      const outWb = XLSX.utils.book_new();

      for (const ch of targetChannels) {
        self.postMessage({
          reqId,
          type: 'progress',
          message: `Building ${ch} sheet for export...`,
        });

        const wsS = resolveSheet(mode, sqsIds, ch);
        const wsR = resolveSheet(mode, rezoIds, ch);
        if (!wsS || !wsR) continue;

        const dimS = getSheetDimensionsFast(wsS);
        const dimR = getSheetDimensionsFast(wsR);
        const sqsHeaders = getRowHeaders(wsS, dimS.lastCol);
        const rezoHeaders = getRowHeaders(wsR, dimR.lastCol);
        const sqsMonthColName = sqsMonthCol || detectSampleMonthColumn(sqsHeaders);
        const rezoMonthColName = rezoMonthCol || detectSampleMonthColumn(rezoHeaders);
        const sqsMonthColIdx = sqsMonthColName ? sqsHeaders.indexOf(sqsMonthColName) : -1;
        const rezoMonthColIdx = rezoMonthColName ? rezoHeaders.indexOf(rezoMonthColName) : -1;

        const rezoMap = new Map<
          string,
          { aa: string | number | boolean; ab: string | number | boolean }
        >();
        for (let r = 1; r < dimR.lastRow; r++) {
          const monthVal =
            rezoMonthColIdx >= 0
              ? getCellDisplay(wsR, r, rezoMonthColIdx) || '(Blank)'
              : 'All';
          if (selectedMonthSet && rezoMonthColIdx >= 0 && !selectedMonthSet.has(monthVal)) {
            continue;
          }
          const kStr = lookupKey(getCellRaw(wsR, r, 0));
          if (!rezoMap.has(kStr)) {
            rezoMap.set(kStr, {
              aa: normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AA)),
              ab: normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AB)),
            });
          }
        }

        const outWs: XLSX.WorkSheet = {};
        let outRowIdx = 0;

        for (let r = 0; r < dimS.lastRow; r++) {
          if (r >= 1 && selectedMonthSet && sqsMonthColIdx >= 0) {
            const m = getCellDisplay(wsS, r, sqsMonthColIdx) || '(Blank)';
            if (!selectedMonthSet.has(m)) continue;
          }

          const origRow: (XLSX.CellObject | undefined)[] = [];
          for (let c = 0; c < SQS_EXPECTED_COLS; c++) {
            const cell = wsS[XLSX.utils.encode_cell({ r, c })];
            origRow.push(cell ? { ...cell } : undefined);
          }

          const newRow: (XLSX.CellObject | undefined)[] = [
            ...origRow.slice(0, 10),
            origRow[11],
            ...origRow.slice(13, 23),
            origRow[10],
            origRow[12],
          ];

          if (r >= 1) {
            const vVal = normalizeBlankToNull(
              newRow[21] && newRow[21].v !== undefined && newRow[21].v !== ''
                ? (newRow[21].v as string | number | boolean)
                : null
            );
            const wVal = normalizeBlankToNull(
              newRow[22] && newRow[22].v !== undefined && newRow[22].v !== ''
                ? (newRow[22].v as string | number | boolean)
                : null
            );
            newRow[21] = makeValueCell(vVal);
            newRow[22] = makeValueCell(wVal);

            const kLookup = lookupKey(
              newRow[0] && newRow[0].v !== undefined
                ? (newRow[0].v as string | number | boolean)
                : null
            );
            const rezoHit = rezoMap.get(kLookup);
            if (!rezoHit) {
              const na: XLSX.CellObject = { t: 'e', v: 0x2a, w: '#N/A' };
              newRow[23] = { ...na };
              newRow[24] = { ...na };
              newRow[25] = { ...na };
              newRow[26] = { ...na };
            } else {
              const m1 = excelEqual(rezoHit.aa, vVal);
              const m2 = excelEqual(rezoHit.ab, wVal);
              newRow[23] = makeValueCell(rezoHit.aa);
              newRow[24] = makeValueCell(rezoHit.ab);
              newRow[25] = makeValueCell(m1);
              newRow[26] = makeValueCell(m2);
            }
          } else {
            newRow[23] = newRow[21] ? { ...newRow[21] } : makeValueCell('K');
            newRow[24] = newRow[22] ? { ...newRow[22] } : makeValueCell('M');
            newRow[25] = makeValueCell('D');
            newRow[26] = makeValueCell('D');
          }

          for (let c = 0; c < 27; c++) {
            if (newRow[c]) {
              outWs[XLSX.utils.encode_cell({ r: outRowIdx, c })] = newRow[c];
            }
          }
          outRowIdx += 1;
        }

        outWs['!ref'] = XLSX.utils.encode_range({
          s: { r: 0, c: 0 },
          e: { r: Math.max(0, outRowIdx - 1), c: 26 },
        });
        XLSX.utils.book_append_sheet(outWb, outWs, ch);
      }

      const bytes = XLSX.write(outWb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
      self.postMessage({ reqId, type: 'result', data: bytes }, { transfer: [bytes] } as unknown as WindowPostMessageOptions);
      return;
    }

    if (msg.type === 'exportFilteredRezo') {
      const {
        mode,
        rezoIds,
        rezoMonthCol,
        selectedMonths,
        activeChannels,
      } = msg;

      const targetChannels: ChannelName[] =
        activeChannels && activeChannels.length > 0 ? activeChannels : [...CHANNELS];
      const selectedMonthSet =
        selectedMonths !== undefined ? new Set<string>(selectedMonths) : null;

      const outWb = XLSX.utils.book_new();

      for (const ch of targetChannels) {
        self.postMessage({
          reqId,
          type: 'progress',
          message: `Exporting ${ch} Rezo sheet...`,
        });

        const wsR = resolveSheet(mode, rezoIds, ch);
        if (!wsR) continue;

        const dimR = getSheetDimensionsFast(wsR);
        const rezoHeaders = getRowHeaders(wsR, dimR.lastCol);
        const rezoMonthColName = rezoMonthCol || detectSampleMonthColumn(rezoHeaders);
        const rezoMonthColIdx = rezoMonthColName ? rezoHeaders.indexOf(rezoMonthColName) : -1;

        const outWs: XLSX.WorkSheet = {};
        let outRowIdx = 0;

        for (let r = 0; r < dimR.lastRow; r++) {
          if (r >= 1 && selectedMonthSet && rezoMonthColIdx >= 0) {
            const monthVal = getCellDisplay(wsR, r, rezoMonthColIdx) || '(Blank)';
            if (!selectedMonthSet.has(monthVal)) continue;
          }

          for (let c = 0; c < dimR.lastCol; c++) {
            const cell = wsR[XLSX.utils.encode_cell({ r, c })];
            if (cell) {
              outWs[XLSX.utils.encode_cell({ r: outRowIdx, c })] = { ...cell };
            }
          }
          outRowIdx += 1;
        }

        outWs['!ref'] = XLSX.utils.encode_range({
          s: { r: 0, c: 0 },
          e: { r: Math.max(0, outRowIdx - 1), c: Math.max(0, dimR.lastCol - 1) },
        });
        XLSX.utils.book_append_sheet(outWb, outWs, ch);
      }

      const bytes = XLSX.write(outWb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
      self.postMessage({ reqId, type: 'result', data: bytes }, { transfer: [bytes] } as unknown as WindowPostMessageOptions);
      return;
    }
  } catch (err) {
    self.postMessage({
      reqId,
      type: 'error',
      error: err instanceof Error ? err.message : 'Worker processing failed.',
    });
  }
};
