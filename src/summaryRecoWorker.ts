import * as XLSX from 'xlsx';

export interface SummaryFileMeta {
  id: string;
  fileName: string;
  sheetName: string;
  rowCount: number;
  hasPivotStatusCol: boolean;
}

export interface PivotStatusRow {
  label: string;
  count: number;
}

export interface SummaryNotMatchedRow {
  rowNumber: number;
  values: string[];
}

export interface SummaryRecoResult {
  fileName: string;
  sheetName: string;
  grandTotal: number;
  headers: string[];
  pivotRows: PivotStatusRow[];
  notMatchedDetails: SummaryNotMatchedRow[];
}

const storedSheets = new Map<string, { sheetName: string; ws: XLSX.WorkSheet }>();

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

function buildHeaderMap(ws: XLSX.WorkSheet, lastCol: number): Map<string, number> {
  const map = new Map<string, number>();
  for (let c = 0; c < lastCol; c++) {
    const h = getCellDisplay(ws, 0, c).toLowerCase().replace(/\s+/g, ' ').trim();
    if (h && !map.has(h)) map.set(h, c);
  }
  return map;
}

self.onmessage = (e: MessageEvent) => {
  const msg = e.data;
  const reqId = msg.reqId;

  try {
    if (msg.type === 'clearFiles') {
      storedSheets.clear();
      self.postMessage({ reqId, type: 'result', data: true });
      return;
    }

    if (msg.type === 'parseFile') {
      const { id, fileName, buffer } = msg as {
        id: string;
        fileName: string;
        buffer: ArrayBuffer;
      };
      const wb = XLSX.read(buffer, { type: 'array', cellNF: true });

      let targetSheet = wb.SheetNames[0];
      let bestScore = -1;
      let bestRows = -1;
      for (const sName of wb.SheetNames) {
        const candidate = wb.Sheets[sName];
        if (!candidate || !candidate['!ref']) continue;
        const dim = getSheetDimensionsFast(candidate);
        const hMap = buildHeaderMap(candidate, dim.lastCol);
        const hasPivot = hMap.has('pivot status');
        const hasStatus = hMap.has('status');
        const hasAllDiff = hMap.has('all difference') || dim.lastCol >= 36;
        const score = (hasPivot ? 4 : 0) + (hasStatus ? 2 : 0) + (hasAllDiff ? 1 : 0);
        if (score > bestScore || (score === bestScore && dim.lastRow > bestRows)) {
          bestScore = score;
          bestRows = dim.lastRow;
          targetSheet = sName;
        }
      }

      const ws = wb.Sheets[targetSheet];
      if (!ws) throw new Error(`${fileName} mein koi valid worksheet nahi mili.`);

      storedSheets.set(id, { sheetName: targetSheet, ws });
      const { lastRow, lastCol } = getSheetDimensionsFast(ws);
      const hdrs = buildHeaderMap(ws, lastCol);

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          id,
          fileName,
          sheetName: targetSheet,
          rowCount: Math.max(0, lastRow - 1),
          hasPivotStatusCol: hdrs.has('pivot status'),
        } satisfies SummaryFileMeta,
      });
      return;
    }

    if (msg.type === 'runSummary') {
      const { id, fileName } = msg as { id: string; fileName: string };
      const entry = storedSheets.get(id);
      if (!entry) throw new Error('File memory mein nahi mili. Dobara upload karein.');

      const { sheetName, ws } = entry;
      const { lastRow, lastCol } = getSheetDimensionsFast(ws);
      if (lastRow < 2) throw new Error('Sheet mein data rows nahi mili.');

      const hdrs = buildHeaderMap(ws, lastCol);
      const headers: string[] = [];
      for (let c = 0; c < lastCol; c++) {
        headers.push(getCellDisplay(ws, 0, c) || XLSX.utils.encode_col(c));
      }
      const idxPivot = hdrs.get('pivot status');
      const idxStatus = hdrs.get('status') ?? 1;
      const idxDupStatus = hdrs.get('duplicate status') ?? 2;
      const idxAllDiff = hdrs.get('all difference') ?? 35;

      if (idxPivot === undefined && !hdrs.has('status') && !hdrs.has('all difference') && lastCol < 36) {
        throw new Error(
          "Sheet mein 'Pivot Status' ya 'Status' / 'All Difference' columns nahi mile."
        );
      }

      const counts = new Map<string, number>();
      const notMatchedDetails: SummaryNotMatchedRow[] = [];
      let grandTotal = 0;

      for (let r = 1; r < lastRow; r++) {
        grandTotal += 1;
        const statusVal = getCellDisplay(ws, r, idxStatus);
        const dupVal = getCellDisplay(ws, r, idxDupStatus);
        const allDiffVal = getCellDisplay(ws, r, idxAllDiff);

        let pivotVal = idxPivot !== undefined ? getCellDisplay(ws, r, idxPivot) : '';
        if (!pivotVal) {
          if (statusVal.toLowerCase() === 'not in rezo') {
            pivotVal = 'Not In Rezo';
          } else if (dupVal.toLowerCase() === 'duplicate false cases') {
            pivotVal = 'Duplicate False Cases';
          } else if (allDiffVal.toUpperCase() === 'TRUETRUETRUETRUE') {
            pivotVal = 'Matched';
          } else {
            pivotVal = 'Not Matched';
          }
        }

        counts.set(pivotVal, (counts.get(pivotVal) ?? 0) + 1);

        if (pivotVal.toLowerCase() === 'not matched') {
          const values: string[] = [];
          for (let c = 0; c < lastCol; c++) {
            values.push(getCellDisplay(ws, r, c));
          }
          notMatchedDetails.push({
            rowNumber: r + 1,
            values,
          });
        }
      }

      const pivotRows: PivotStatusRow[] = Array.from(counts.entries())
        .map(([label, count]) => ({ label, count }))
        .sort((a, b) => a.label.localeCompare(b.label));

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          fileName,
          sheetName,
          grandTotal,
          headers,
          pivotRows,
          notMatchedDetails,
        } satisfies SummaryRecoResult,
      });
      return;
    }
  } catch (err) {
    self.postMessage({
      reqId,
      type: 'error',
      error: err instanceof Error ? err.message : 'Summary calculation failed.',
    });
  }
};
