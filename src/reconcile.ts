import * as XLSX from 'xlsx';

export const CHANNELS = ['Arena', 'Nexa', 'TV'] as const;
export type ChannelName = (typeof CHANNELS)[number];

export interface ParsedChannelFile {
  channel: ChannelName;
  fileName: string;
  worksheet: XLSX.WorkSheet;
  rowCount: number;
  colCount: number;
  headers: string[];
  alreadyReconciled: boolean;
}

export interface ParsedWorkbookInfo {
  fileName: string;
  workbook: XLSX.WorkBook;
  sheetNames: string[];
  hasAllChannels: boolean;
  missingChannels: string[];
  headersByChannel: Record<ChannelName, string[]>;
  rowCountsByChannel: Record<ChannelName, number>;
  colCountsByChannel: Record<ChannelName, number>;
  alreadyReconciledChannels: ChannelName[];
}

export interface ReconcileRowResult {
  channel: ChannelName;
  rowNumber: number; // 1-based Excel row number (starts at 2)
  key: string;
  sampleMonth: string;
  sqsCol1: string; // Original K -> shifted to V
  sqsCol2: string; // Original M -> shifted to W
  rezoCol1: string; // Rezo AA (or "#N/A")
  rezoCol2: string; // Rezo AB (or "#N/A")
  foundInRezo: boolean;
  matchCol1: boolean | null; // Z: null when #N/A
  matchCol2: boolean | null; // AA: null when #N/A
  status: 'matched' | 'mismatch' | 'not_found';
}

export interface SampleMonthChannelStats {
  sampleMonth: string;
  sqsCount: number;
  rezoCount: number;
  difference: number; // sqsCount - rezoCount
  matchedCount: number;
  notFoundCount: number;
  mismatchRowsCount: number;
  falseCellsCount: number;
}

export interface ChannelSummary {
  channel: ChannelName;
  sqsTotalRows: number;
  rezoTotalRows: number;
  foundCount: number;
  notFoundCount: number; // SUMPRODUCT(--ISERROR(X2:X{n}))
  falseCellsCount: number; // CountIf(Z2:AA{n}, False)
  col1FalseCount: number;
  col2FalseCount: number;
  matchedRowsCount: number;
  mismatchRowsCount: number;
  col1Header: string;
  col2Header: string;
  sqsSampleMonthCol: string;
  rezoSampleMonthCol: string;
  sampleMonthStats: SampleMonthChannelStats[];
}

export interface ReconciliationResult {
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
  rows: ReconcileRowResult[];
  reconciledSqsWorkbook: XLSX.WorkBook;
}

const SQS_EXPECTED_COLS = 23; // A:W
const REZO_COL_AA = 26; // 0-indexed (AA = 27th column)
const REZO_COL_AB = 27; // 0-indexed (AB = 28th column)
const SQS_COL_K = 10; // 0-indexed (K = 11th column)
const SQS_COL_M = 12; // 0-indexed (M = 13th column)

function getCellRaw(ws: XLSX.WorkSheet, r: number, c: number): string | number | boolean | null {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = ws[addr];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') {
    return null;
  }
  return cell.v as string | number | boolean;
}

function getCellDisplay(ws: XLSX.WorkSheet, r: number, c: number): string {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = ws[addr];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') {
    return '';
  }
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return String(cell.w).trim();
  }
  return String(cell.v).trim();
}

function getSheetDimensions(ws: XLSX.WorkSheet): { lastRow: number; lastCol: number } {
  if (!ws['!ref']) return { lastRow: 0, lastCol: 0 };
  const range = XLSX.utils.decode_range(ws['!ref']);
  let maxR = 0;
  let maxC = 0;
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') {
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
  }
  return { lastRow: maxR + 1, lastCol: maxC + 1 };
}

function getRowHeaders(ws: XLSX.WorkSheet, colCount: number): string[] {
  const headers: string[] = [];
  for (let c = 0; c < colCount; c++) {
    const label = getCellDisplay(ws, 0, c);
    headers.push(label || XLSX.utils.encode_col(c));
  }
  return headers;
}

export function detectSampleMonthColumn(headers: string[]): string {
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

export function parseSingleChannelFile(
  channel: ChannelName,
  fileName: string,
  buffer: ArrayBuffer
): ParsedChannelFile {
  const workbook = XLSX.read(buffer, { type: 'array', cellNF: true });
  const ws = workbook.Sheets[channel] ?? workbook.Sheets[workbook.SheetNames[0]];
  if (!ws) {
    throw new Error(`${fileName} mein koi worksheet nahi mili.`);
  }
  const { lastRow, lastCol } = getSheetDimensions(ws);
  const z1 = getCellDisplay(ws, 0, 25);
  return {
    channel,
    fileName,
    worksheet: ws,
    rowCount: Math.max(0, lastRow - 1),
    colCount: lastCol,
    headers: getRowHeaders(ws, lastCol),
    alreadyReconciled: z1.toUpperCase() === 'D',
  };
}

export function buildWorkbookInfoFromChannels(
  label: string,
  files: Partial<Record<ChannelName, ParsedChannelFile>>
): ParsedWorkbookInfo {
  const workbook = XLSX.utils.book_new();
  const missingChannels: string[] = [];
  const headersByChannel = {} as Record<ChannelName, string[]>;
  const rowCountsByChannel = {} as Record<ChannelName, number>;
  const colCountsByChannel = {} as Record<ChannelName, number>;
  const alreadyReconciledChannels: ChannelName[] = [];

  for (const ch of CHANNELS) {
    const f = files[ch];
    if (!f) {
      missingChannels.push(ch);
      headersByChannel[ch] = [];
      rowCountsByChannel[ch] = 0;
      colCountsByChannel[ch] = 0;
      continue;
    }
    XLSX.utils.book_append_sheet(workbook, f.worksheet, ch);
    headersByChannel[ch] = f.headers;
    rowCountsByChannel[ch] = f.rowCount;
    colCountsByChannel[ch] = f.colCount;
    if (f.alreadyReconciled) {
      alreadyReconciledChannels.push(ch);
    }
  }

  return {
    fileName: label,
    workbook,
    sheetNames: workbook.SheetNames,
    hasAllChannels: missingChannels.length === 0,
    missingChannels,
    headersByChannel,
    rowCountsByChannel,
    colCountsByChannel,
    alreadyReconciledChannels,
  };
}

export function parseExcelFile(fileName: string, buffer: ArrayBuffer): ParsedWorkbookInfo {
  const workbook = XLSX.read(buffer, { type: 'array', cellNF: true });
  const missingChannels: string[] = [];
  const headersByChannel = {} as Record<ChannelName, string[]>;
  const rowCountsByChannel = {} as Record<ChannelName, number>;
  const colCountsByChannel = {} as Record<ChannelName, number>;
  const alreadyReconciledChannels: ChannelName[] = [];

  for (const ch of CHANNELS) {
    const ws = workbook.Sheets[ch];
    if (!ws) {
      missingChannels.push(ch);
      headersByChannel[ch] = [];
      rowCountsByChannel[ch] = 0;
      colCountsByChannel[ch] = 0;
      continue;
    }
    const { lastRow, lastCol } = getSheetDimensions(ws);
    rowCountsByChannel[ch] = Math.max(0, lastRow - 1);
    colCountsByChannel[ch] = lastCol;
    headersByChannel[ch] = getRowHeaders(ws, lastCol);

    const z1 = getCellDisplay(ws, 0, 25); // Z1
    if (z1.toUpperCase() === 'D') {
      alreadyReconciledChannels.push(ch);
    }
  }

  return {
    fileName,
    workbook,
    sheetNames: workbook.SheetNames,
    hasAllChannels: missingChannels.length === 0,
    missingChannels,
    headersByChannel,
    rowCountsByChannel,
    colCountsByChannel,
    alreadyReconciledChannels,
  };
}

function normalizeBlankToNull(val: string | number | boolean | null): string | number | boolean {
  if (val === null || val === undefined || val === '') {
    return 'null';
  }
  return val;
}

function excelEqual(a: string | number | boolean, b: string | number | boolean): boolean {
  if (typeof a === 'string' && typeof b === 'string') {
    return a.toLowerCase() === b.toLowerCase();
  }
  return a === b;
}

function formatKey(val: string | number | boolean | null): string {
  if (val === null || val === undefined) return '';
  return String(val);
}

function lookupKey(val: string | number | boolean | null): string {
  if (val === null || val === undefined) return '';
  return typeof val === 'string' ? val.toLowerCase() : String(val);
}

function cloneCell(cell: XLSX.CellObject | undefined): XLSX.CellObject | undefined {
  if (!cell) return undefined;
  return { ...cell };
}

function makeValueCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

export interface ReconcileOptions {
  sqsSampleMonthCol?: Partial<Record<ChannelName, string>>;
  rezoSampleMonthCol?: Partial<Record<ChannelName, string>>;
  selectedMonths?: string[];
  activeChannels?: ChannelName[];
}

export function getAvailableSampleMonths(
  sqsInfo: ParsedWorkbookInfo,
  rezoInfo: ParsedWorkbookInfo,
  sqsMonthColName?: string,
  rezoMonthColName?: string,
  activeChannels: readonly ChannelName[] = CHANNELS
): string[] {
  const monthsSet = new Set<string>();

  for (const ch of activeChannels) {
    const wsS = sqsInfo.workbook.Sheets[ch];
    if (wsS) {
      const dimS = getSheetDimensions(wsS);
      const headersS = getRowHeaders(wsS, dimS.lastCol);
      const colNameS = sqsMonthColName || detectSampleMonthColumn(headersS);
      const colIdxS = colNameS ? headersS.indexOf(colNameS) : -1;
      if (colIdxS >= 0) {
        for (let r = 1; r < dimS.lastRow; r++) {
          monthsSet.add(getCellDisplay(wsS, r, colIdxS) || '(Blank)');
        }
      }
    }

    const wsR = rezoInfo.workbook.Sheets[ch];
    if (wsR) {
      const dimR = getSheetDimensions(wsR);
      const headersR = getRowHeaders(wsR, dimR.lastCol);
      const colNameR = rezoMonthColName || detectSampleMonthColumn(headersR);
      const colIdxR = colNameR ? headersR.indexOf(colNameR) : -1;
      if (colIdxR >= 0) {
        for (let r = 1; r < dimR.lastRow; r++) {
          monthsSet.add(getCellDisplay(wsR, r, colIdxR) || '(Blank)');
        }
      }
    }
  }

  return Array.from(monthsSet);
}

export function runReconciliation(
  sqsInfo: ParsedWorkbookInfo,
  rezoInfo: ParsedWorkbookInfo,
  options: ReconcileOptions = {}
): ReconciliationResult {
  const targetChannels: readonly ChannelName[] =
    options.activeChannels && options.activeChannels.length > 0
      ? options.activeChannels
      : CHANNELS;

  const missingSqs = targetChannels.filter((ch) => !sqsInfo.workbook.Sheets[ch]);
  const missingRezo = targetChannels.filter((ch) => !rezoInfo.workbook.Sheets[ch]);
  if (missingSqs.length > 0) {
    throw new Error(`SQS mein missing channels: ${missingSqs.join(', ')}.`);
  }
  if (missingRezo.length > 0) {
    throw new Error(`Rezo mein missing channels: ${missingRezo.join(', ')}.`);
  }
  const reconciledTarget = sqsInfo.alreadyReconciledChannels.filter((ch) =>
    targetChannels.includes(ch)
  );
  if (reconciledTarget.length > 0) {
    throw new Error(
      `Macro SQS par pehle hi chal chuka hai (sheet ${reconciledTarget.join(', ')}, Z1 = D). Original SQS file upload karein.`
    );
  }

  const monthFilterActive = options.selectedMonths !== undefined;
  const selectedMonthSet = monthFilterActive ? new Set(options.selectedMonths) : null;
  if (selectedMonthSet && selectedMonthSet.size === 0) {
    throw new Error('Kam se kam ek Sample Month select karein.');
  }

  // Deep clone SQS workbook for output export
  const outWb: XLSX.WorkBook = {
    SheetNames: [...sqsInfo.workbook.SheetNames],
    Sheets: {},
  };
  for (const name of sqsInfo.workbook.SheetNames) {
    const srcWs = sqsInfo.workbook.Sheets[name];
    const cloned: XLSX.WorkSheet = {};
    for (const key of Object.keys(srcWs)) {
      if (key.startsWith('!')) {
        cloned[key] = structuredClone(srcWs[key]);
      } else {
        cloned[key] = cloneCell(srcWs[key] as XLSX.CellObject);
      }
    }
    outWb.Sheets[name] = cloned;
  }

  const allRows: ReconcileRowResult[] = [];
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

    const wsS = outWb.Sheets[ch];
    const wsR = rezoInfo.workbook.Sheets[ch];

    const dimS = getSheetDimensions(wsS);
    const dimR = getSheetDimensions(wsR);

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

    const sqsMonthColName =
      options.sqsSampleMonthCol?.[ch] ?? detectSampleMonthColumn(sqsHeaders);
    const rezoMonthColName =
      options.rezoSampleMonthCol?.[ch] ?? detectSampleMonthColumn(rezoHeaders);

    const sqsMonthColIdx = sqsMonthColName ? sqsHeaders.indexOf(sqsMonthColName) : -1;
    const rezoMonthColIdx = rezoMonthColName ? rezoHeaders.indexOf(rezoMonthColName) : -1;

    // 1) Build Rezo lookup map (first occurrence wins like VLOOKUP(..., 0))
    //    Also count Rezo rows per Sample Month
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
      const rawKey = getCellRaw(wsR, r, 0); // Col A
      const kStr = lookupKey(rawKey);
      const aa = normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AA));
      const ab = normalizeBlankToNull(getCellRaw(wsR, r, REZO_COL_AB));

      if (!rezoMap.has(kStr)) {
        rezoMap.set(kStr, { aa, ab });
      }

      rezoMonthCounts.set(monthVal, (rezoMonthCounts.get(monthVal) ?? 0) + 1);
    }

    // 2) Process SQS:
    //    BlanksToNull on K (10) & M (12)
    //    Shift K and M to V (21) and W (22), shifting L, N..W left
    const col1Header = getCellDisplay(wsS, 0, SQS_COL_K) || 'K';
    const col2Header = getCellDisplay(wsS, 0, SQS_COL_M) || 'M';

    let chFound = 0;
    let chNotFound = 0;
    let chFalseCells = 0;
    let chCol1False = 0;
    let chCol2False = 0;
    let chMatchedRows = 0;
    let chMismatchRows = 0;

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

    // Seed all Rezo months so months only in Rezo also appear
    for (const [m, cnt] of rezoMonthCounts.entries()) {
      const st = ensureMonthStat(m);
      st.rezoCount = cnt;
    }

    // Transform rows in outWb sheet to match macro's exact A:AA structure
    let outRowIdx = 0;
    let sqsTotal = 0;
    for (let r = 0; r < dimS.lastRow; r++) {
      // Read original row 0..22
      const origRow: (XLSX.CellObject | undefined)[] = [];
      for (let c = 0; c < SQS_EXPECTED_COLS; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        origRow.push(cloneCell(wsS[addr] as XLSX.CellObject | undefined));
        delete wsS[addr];
      }

      if (r >= 1 && selectedMonthSet && sqsMonthColIdx >= 0) {
        const cObj = origRow[sqsMonthColIdx];
        const rowMonth =
          !cObj || cObj.v === undefined || cObj.v === null || cObj.v === ''
            ? '(Blank)'
            : (cObj.w !== undefined && cObj.w !== null && String(cObj.w).trim() !== ''
                ? String(cObj.w)
                : String(cObj.v)
              ).trim();
        if (!selectedMonthSet.has(rowMonth)) {
          continue;
        }
      }

      // New layout:
      // 0..9   = orig 0..9 (A..J)
      // 10     = orig 11 (L)
      // 11..20 = orig 13..22 (N..W)
      // 21 (V) = orig 10 (K)
      // 22 (W) = orig 12 (M)
      const newRow: (XLSX.CellObject | undefined)[] = [
        ...origRow.slice(0, 10),
        origRow[11],
        ...origRow.slice(13, 23),
        origRow[10],
        origRow[12],
      ];

      if (r >= 1) {
        // BlanksToNull on V (21) and W (22)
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

        const rawKey = newRow[0] && newRow[0].v !== undefined ? (newRow[0].v as string | number | boolean) : null;
        const kLookup = lookupKey(rawKey);
        const rezoHit = rezoMap.get(kLookup);

        const sampleMonth =
          sqsMonthColIdx >= 0
            ? (() => {
                const cObj = origRow[sqsMonthColIdx];
                if (!cObj || cObj.v === undefined || cObj.v === null || cObj.v === '') {
                  return '(Blank)';
                }
                return (cObj.w !== undefined && cObj.w !== null && String(cObj.w).trim() !== ''
                  ? String(cObj.w)
                  : String(cObj.v)
                ).trim();
              })()
            : 'All';

        const mStat = ensureMonthStat(sampleMonth);
        mStat.sqsCount += 1;
        sqsTotal += 1;

        if (!rezoHit) {
          chNotFound += 1;
          mStat.notFoundCount += 1;

          // Excel #N/A error cells for X, Y, Z, AA
          newRow[23] = { t: 'e', v: 0x2a, w: '#N/A' };
          newRow[24] = { t: 'e', v: 0x2a, w: '#N/A' };
          newRow[25] = { t: 'e', v: 0x2a, w: '#N/A' };
          newRow[26] = { t: 'e', v: 0x2a, w: '#N/A' };

          allRows.push({
            channel: ch,
            rowNumber: r + 1,
            key: formatKey(rawKey),
            sampleMonth,
            sqsCol1: String(vVal),
            sqsCol2: String(wVal),
            rezoCol1: '#N/A',
            rezoCol2: '#N/A',
            foundInRezo: false,
            matchCol1: null,
            matchCol2: null,
            status: 'not_found',
          });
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

          newRow[23] = makeValueCell(rezoHit.aa);
          newRow[24] = makeValueCell(rezoHit.ab);
          newRow[25] = makeValueCell(m1);
          newRow[26] = makeValueCell(m2);

          allRows.push({
            channel: ch,
            rowNumber: r + 1,
            key: formatKey(rawKey),
            sampleMonth,
            sqsCol1: String(vVal),
            sqsCol2: String(wVal),
            rezoCol1: String(rezoHit.aa),
            rezoCol2: String(rezoHit.ab),
            foundInRezo: true,
            matchCol1: m1,
            matchCol2: m2,
            status: m1 && m2 ? 'matched' : 'mismatch',
          });
        }
      } else {
        // Header row: X1 = V1, Y1 = W1, Z1 = "D", AA1 = "D"
        newRow[23] = cloneCell(newRow[21]) ?? makeValueCell(col1Header);
        newRow[24] = cloneCell(newRow[22]) ?? makeValueCell(col2Header);
        newRow[25] = makeValueCell('D');
        newRow[26] = makeValueCell('D');
      }

      for (let c = 0; c < 27; c++) {
        if (newRow[c]) {
          wsS[XLSX.utils.encode_cell({ r: outRowIdx, c })] = newRow[c];
        }
      }
      outRowIdx += 1;
    }

    wsS['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, outRowIdx - 1), c: 26 },
    });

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

  return {
    sqsFileName: sqsInfo.fileName,
    rezoFileName: rezoInfo.fileName,
    totalSqsRows,
    totalRezoRows,
    totalFound,
    totalNotFound,
    totalFalseCells,
    totalMatchedRows,
    totalMismatchRows,
    channels: channelSummaries,
    rows: allRows,
    reconciledSqsWorkbook: outWb,
  };
}

export function downloadReconciledSqs(result: ReconciliationResult): void {
  const baseName = result.sqsFileName.replace(/\.(xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(result.reconciledSqsWorkbook, `${baseName}_Reconciled.xlsx`);
}

export function downloadSummaryWorkbook(result: ReconciliationResult): void {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Channel Summary
  const summaryRows = CHANNELS.map((ch) => {
    const s = result.channels[ch];
    return {
      Channel: ch,
      'SQS Total Count': s.sqsTotalRows,
      'Rezo Total Count': s.rezoTotalRows,
      'Count Diff (SQS - Rezo)': s.sqsTotalRows - s.rezoTotalRows,
      'Found in Rezo': s.foundCount,
      'Not Found in Rezo (#N/A)': s.notFoundCount,
      'Matched Rows (Both TRUE)': s.matchedRowsCount,
      'Mismatch Rows': s.mismatchRowsCount,
      'FALSE Cells (Z:AA)': s.falseCellsCount,
      [`${s.col1Header} (Z) FALSE`]: s.col1FalseCount,
      [`${s.col2Header} (AA) FALSE`]: s.col2FalseCount,
    };
  });
  summaryRows.push({
    Channel: 'TOTAL' as ChannelName,
    'SQS Total Count': result.totalSqsRows,
    'Rezo Total Count': result.totalRezoRows,
    'Count Diff (SQS - Rezo)': result.totalSqsRows - result.totalRezoRows,
    'Found in Rezo': result.totalFound,
    'Not Found in Rezo (#N/A)': result.totalNotFound,
    'Matched Rows (Both TRUE)': result.totalMatchedRows,
    'Mismatch Rows': result.totalMismatchRows,
    'FALSE Cells (Z:AA)': result.totalFalseCells,
    'Col 1 (Z) FALSE': CHANNELS.reduce((a, c) => a + result.channels[c].col1FalseCount, 0),
    'Col 2 (AA) FALSE': CHANNELS.reduce((a, c) => a + result.channels[c].col2FalseCount, 0),
  } as (typeof summaryRows)[number]);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'Channel Summary');

  // Sheet 2: Sample Month Wise
  const monthRows: Record<string, string | number>[] = [];
  for (const ch of CHANNELS) {
    for (const m of result.channels[ch].sampleMonthStats) {
      monthRows.push({
        Channel: ch,
        'Sample Month': m.sampleMonth,
        'SQS Count': m.sqsCount,
        'Rezo Count': m.rezoCount,
        'Difference (SQS - Rezo)': m.difference,
        'Matched Rows': m.matchedCount,
        'Not Found in Rezo': m.notFoundCount,
        'Mismatch Rows': m.mismatchRowsCount,
        'FALSE Cells': m.falseCellsCount,
      });
    }
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthRows), 'Sample Month Wise');

  // Sheet 3: Discrepancies
  const issues = result.rows
    .filter((r) => r.status !== 'matched')
    .map((r) => ({
      Channel: r.channel,
      'Excel Row': r.rowNumber,
      'Key (Col A)': r.key,
      'Sample Month': r.sampleMonth,
      Status: r.status === 'not_found' ? 'Not Found in Rezo' : 'Mismatch',
      'SQS Col 1 (V)': r.sqsCol1,
      'Rezo AA (X)': r.rezoCol1,
      'Match Z': r.matchCol1 === null ? '#N/A' : r.matchCol1,
      'SQS Col 2 (W)': r.sqsCol2,
      'Rezo AB (Y)': r.rezoCol2,
      'Match AA': r.matchCol2 === null ? '#N/A' : r.matchCol2,
    }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(issues), 'Discrepancies');

  XLSX.writeFile(wb, 'SQS_vs_Rezo_Summary_Report.xlsx');
}
