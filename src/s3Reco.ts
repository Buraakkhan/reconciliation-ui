import * as XLSX from 'xlsx';

export interface ParsedS3File {
  fileName: string;
  workbook: XLSX.WorkBook;
  rowCount: number;
  headers: string[];
}

export interface S3StatusSummaryItem {
  status: string;
  totalCount: number;
  passedCount: number;
  failedCount: number;
}

export interface S3IssueRow {
  rowNumber: number;
  compositeKey: string;
  vin: string;
  channel: string;
  status: string;
  dateValue: string;
  reopencount: string;
  iteration: string;
  resolved: string;
  dateOfResolution: string;
  reason: string;
}

export interface S3RecoResult {
  fileName: string;
  referenceDate: string;
  cutoffDate: string;
  dateColumn: string;
  totalRows: number;
  totalPassed: number;
  totalFailed: number;
  notSentFailed: number;
  pendingFailed: number;
  openInProgressFailed: number;
  reOpenFailed: number;
  statusSummary: S3StatusSummaryItem[];
  issueRows: S3IssueRow[];
}

function getCellDisplay(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return String(cell.w).trim();
  }
  return String(cell.v).trim();
}

function getCellRaw(ws: XLSX.WorkSheet, r: number, c: number): string | number | boolean | null {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return null;
  return cell.v as string | number | boolean;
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
    let hasAny = false;
    for (let c = 0; c < Math.min(8, maxHeaderCol || range.e.c + 1); c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: lastRow - 1, c })];
      if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') {
        hasAny = true;
        break;
      }
    }
    if (hasAny) break;
    lastRow -= 1;
  }

  return {
    lastRow,
    lastCol: maxHeaderCol > 0 ? maxHeaderCol : range.e.c + 1,
  };
}

function isNullOrBlank(val: string | number | boolean | null, display: string): boolean {
  if (val === null || val === undefined) return true;
  const s = display.trim().toLowerCase();
  return s === '' || s === 'null';
}

// Returns YYYY-MM-DD or null
function parseToIsoDate(
  raw: string | number | boolean | null,
  display: string
): string | null {
  if (typeof raw === 'number' && raw > 20000 && raw < 80000) {
    // Excel date serial
    const utcDays = Math.floor(raw - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(d.getTime())) {
      return d.toISOString().slice(0, 10);
    }
  }

  const s = (display || (raw !== null ? String(raw) : '')).trim();
  if (!s) return null;

  // YYYY-MM-DD (with optional time)
  const isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const [, y, m, d] = isoMatch;
    return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
  }

  // MM/DD/YYYY or MM-DD-YYYY (as seen in concern_date: 12-05-2026, psf_date: 12/04/2026)
  const mdyMatch = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
  if (mdyMatch) {
    const [, p1, p2, y] = mdyMatch;
    const n1 = Number(p1);
    const n2 = Number(p2);
    // If first part > 12, treat as DD/MM/YYYY, else MM/DD/YYYY
    const month = n1 > 12 ? n2 : n1;
    const day = n1 > 12 ? n1 : n2;
    return `${y}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  }

  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  return null;
}

export function subtractDaysIso(isoDate: string, days: number): string {
  const [y, m, d] = isoDate.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - days);
  return dt.toISOString().slice(0, 10);
}

export function getTodayIso(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function parseS3File(fileName: string, buffer: ArrayBuffer): ParsedS3File {
  const workbook = XLSX.read(buffer, { type: 'array', cellNF: true });
  const ws = workbook.Sheets[workbook.SheetNames[0]];
  if (!ws) {
    throw new Error(`${fileName} mein koi worksheet nahi mili.`);
  }
  const { lastRow, lastCol } = getSheetDimensionsFast(ws);
  const headers: string[] = [];
  for (let c = 0; c < lastCol; c++) {
    headers.push(getCellDisplay(ws, 0, c) || XLSX.utils.encode_col(c));
  }
  return {
    fileName,
    workbook,
    rowCount: Math.max(0, lastRow - 1),
    headers,
  };
}

export function runS3Reco(
  file: ParsedS3File,
  referenceDate: string,
  dateColumnName = 'date_of_resolution'
): S3RecoResult {
  const ws = file.workbook.Sheets[file.workbook.SheetNames[0]];
  if (!ws) throw new Error('Worksheet nahi mili.');

  const { lastRow, lastCol } = getSheetDimensionsFast(ws);
  if (lastRow < 2) {
    throw new Error('File mein data rows nahi mili.');
  }

  const colIndex = new Map<string, number>();
  for (let c = 0; c < lastCol; c++) {
    const h = getCellDisplay(ws, 0, c).trim().toLowerCase();
    if (h) colIndex.set(h, c);
  }

  const idxRemarks = colIndex.get('autovynremarks');
  const idxReopenCount = colIndex.get('reopencount');
  const idxIteration = colIndex.get('iteration');
  const idxResolved = colIndex.get('resolved');
  const idxDateOfRes = colIndex.get('date_of_resolution');
  const idxDateCol = colIndex.get(dateColumnName.trim().toLowerCase());

  if (idxRemarks === undefined) {
    throw new Error("Column 'autovynremarks' file mein nahi mila.");
  }
  if (
    idxReopenCount === undefined ||
    idxIteration === undefined ||
    idxResolved === undefined ||
    idxDateOfRes === undefined
  ) {
    throw new Error(
      "Required columns missing hain (reopencount, iteration, resolved, date_of_resolution)."
    );
  }
  if (idxDateCol === undefined) {
    throw new Error(`Date column '${dateColumnName}' file mein nahi mila.`);
  }

  const idxComposite = colIndex.get('composite_key') ?? 0;
  const idxVin = colIndex.get('vin');
  const idxChannel = colIndex.get('channel');

  const cutoffDate = subtractDaysIso(referenceDate, 7);

  const summaryMap = new Map<string, S3StatusSummaryItem>();
  const issueRows: S3IssueRow[] = [];

  let totalPassed = 0;
  let totalFailed = 0;
  let notSentFailed = 0;
  let pendingFailed = 0;
  let openInProgressFailed = 0;
  let reOpenFailed = 0;

  for (let r = 1; r < lastRow; r++) {
    const statusRaw = getCellDisplay(ws, r, idxRemarks) || '(Blank)';
    const statusNorm = statusRaw.trim().toLowerCase();

    const dateDisplay = getCellDisplay(ws, r, idxDateCol);
    const dateRaw = getCellRaw(ws, r, idxDateCol);
    const parsedIso = parseToIsoDate(dateRaw, dateDisplay);

    const reopenDisp = getCellDisplay(ws, r, idxReopenCount);
    const iterDisp = getCellDisplay(ws, r, idxIteration);
    const resDisp = getCellDisplay(ws, r, idxResolved);
    const dorDisp = getCellDisplay(ws, r, idxDateOfRes);

    const reopenNull = isNullOrBlank(getCellRaw(ws, r, idxReopenCount), reopenDisp);
    const iterNull = isNullOrBlank(getCellRaw(ws, r, idxIteration), iterDisp);
    const resNull = isNullOrBlank(getCellRaw(ws, r, idxResolved), resDisp);
    const dorNull = isNullOrBlank(getCellRaw(ws, r, idxDateOfRes), dorDisp);

    let failReason = '';

    if (statusNorm === 'not sent to rezo') {
      if (!parsedIso) {
        failReason = `${dateColumnName} date missing/invalid`;
      } else if (parsedIso > cutoffDate) {
        failReason = `${dateColumnName} ${parsedIso} > cutoff ${cutoffDate} (Current - 7 tak ya pehle honi chahiye)`;
      }
      if (failReason) notSentFailed += 1;
    } else if (statusNorm === 'pending with rezo') {
      if (!parsedIso) {
        failReason = `${dateColumnName} date missing/invalid`;
      } else if (parsedIso <= cutoffDate) {
        failReason = `${dateColumnName} ${parsedIso} <= cutoff ${cutoffDate} (Current - 7 se aage ki date honi chahiye)`;
      }
      if (failReason) pendingFailed += 1;
    } else if (statusNorm === 'open' || statusNorm === 'in progress') {
      const nonNullCols: string[] = [];
      if (!reopenNull) nonNullCols.push(`reopencount=${reopenDisp}`);
      if (!iterNull) nonNullCols.push(`iteration=${iterDisp}`);
      if (!resNull) nonNullCols.push(`resolved=${resDisp}`);
      if (!dorNull) nonNullCols.push(`date_of_resolution=${dorDisp}`);
      if (nonNullCols.length > 0) {
        failReason = `Null hona chahiye, par non-null mila: ${nonNullCols.join(', ')}`;
        openInProgressFailed += 1;
      }
    } else if (statusNorm === 're-open' || statusNorm === 'in-progress re-open') {
      const nullCols: string[] = [];
      if (reopenNull) nullCols.push('reopencount');
      if (iterNull) nullCols.push('iteration');
      if (resNull) nullCols.push('resolved');
      if (dorNull) nullCols.push('date_of_resolution');
      if (nullCols.length > 0) {
        failReason = `Null nahi hona chahiye, par blank/null mila: ${nullCols.join(', ')}`;
        reOpenFailed += 1;
      }
    }

    const stEntry = summaryMap.get(statusRaw) ?? {
      status: statusRaw,
      totalCount: 0,
      passedCount: 0,
      failedCount: 0,
    };
    stEntry.totalCount += 1;

    if (failReason) {
      totalFailed += 1;
      stEntry.failedCount += 1;
      issueRows.push({
        rowNumber: r + 1,
        compositeKey: getCellDisplay(ws, r, idxComposite),
        vin: idxVin !== undefined ? getCellDisplay(ws, r, idxVin) : '',
        channel: idxChannel !== undefined ? getCellDisplay(ws, r, idxChannel) : '',
        status: statusRaw,
        dateValue: parsedIso ?? (dateDisplay || '(Blank)'),
        reopencount: reopenDisp || 'null',
        iteration: iterDisp || 'null',
        resolved: resDisp || 'null',
        dateOfResolution: dorDisp || 'null',
        reason: failReason,
      });
    } else {
      totalPassed += 1;
      stEntry.passedCount += 1;
    }

    summaryMap.set(statusRaw, stEntry);
  }

  const statusSummary = Array.from(summaryMap.values()).sort(
    (a, b) => b.totalCount - a.totalCount
  );

  return {
    fileName: file.fileName,
    referenceDate,
    cutoffDate,
    dateColumn: dateColumnName,
    totalRows: lastRow - 1,
    totalPassed,
    totalFailed,
    notSentFailed,
    pendingFailed,
    openInProgressFailed,
    reOpenFailed,
    statusSummary,
    issueRows,
  };
}

export function downloadS3RecoReport(result: S3RecoResult): void {
  const wb = XLSX.utils.book_new();

  const summarySheet = result.statusSummary.map((s) => ({
    autovynremarks: s.status,
    'Total Count': s.totalCount,
    'Valid (Pass)': s.passedCount,
    'Issue (Fail)': s.failedCount,
  }));
  summarySheet.push({
    autovynremarks: 'TOTAL',
    'Total Count': result.totalRows,
    'Valid (Pass)': result.totalPassed,
    'Issue (Fail)': result.totalFailed,
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summarySheet), 'Status Summary');

  const issuesSheet = result.issueRows.map((row) => ({
    'Excel Row': row.rowNumber,
    composite_key: row.compositeKey,
    vin: row.vin,
    channel: row.channel,
    autovynremarks: row.status,
    [result.dateColumn]: row.dateValue,
    reopencount: row.reopencount,
    iteration: row.iteration,
    resolved: row.resolved,
    date_of_resolution: row.dateOfResolution,
    'Issue Reason': row.reason,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(issuesSheet), 'Failed Cases');

  const base = result.fileName.replace(/\.(csv|xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(wb, `${base}_S3_Reco_Report.xlsx`);
}
