import * as XLSX from 'xlsx';

export interface CxmsRezoFileMeta {
  id: string;
  fileName: string;
  rowCount: number;
  colCount: number;
}

export interface CxmsRezoIssueRow {
  rowNumber: number;
  uniqueKey: string;
  status: string;
  duplicateStatus: string;
  psfLeadId: string;
  customerName: string;
  vin: string;
  cxmsPsf: string;
  rezoPsf: string;
  diffPsf: boolean | null;
  cxmsNps: string;
  rezoNps: string;
  diffNps: boolean | null;
  cxmsPsfSrc: string;
  rezoPsfSrc: string;
  diffPsfSrc: boolean | null;
  cxmsNpsSrc: string;
  rezoNpsSrc: string;
  diffNpsSrc: boolean | null;
  allDiff: string;
  excelValues: string[];
}

export interface CxmsRezoResult {
  cxmsFileName: string;
  rezoFileName: string;
  excelHeaders: string[];
  totalCxmsRows: number;
  totalRezoRows: number;
  inRezoCount: number;
  notInRezoCount: number;
  duplicateInCxmsCount: number;
  duplicateUniqueKeysCount: number;
  duplicateTrueCount: number;
  duplicateFalseCount: number;
  allTrueCount: number;
  mismatchRowsCount: number;
  psfFalseCount: number;
  npsFalseCount: number;
  psfSrcFalseCount: number;
  npsSrcFalseCount: number;
  filteredTotalCount: number;
  rezoDuplicateMatches: number;
  rezoAfterRemovingDup: number;
  rezoInCxmsCount: number;
  allDiffSummary: Array<{ allDiff: string; count: number }>;
  issueRows: CxmsRezoIssueRow[];
}

const MAIN_RECO_HEADERS = [
  'Unique',
  'Status',
  'Duplicate Status',
  'PSF Lead ID',
  'Customer Name',
  'Middle Name',
  'Last Name',
  'Dealer Code',
  'Invoice Date',
  'Parent Group',
  'VIN',
  'Contact Number',
  'Contact Number',
  'Campaign DPS ID',
  'Region',
  'MI Insurance Date',
  'DMS Transaction No',
  'NPS Rating (1st)',
  'NPS Rating (Confirm)',
  'Duplicate Flag',
  'Overall Status',
  'ChatBot Response',
  'Response Source',
  'psf_rating CXMS',
  'NPS CXMS',
  'psf_rating_source CXMS',
  'nps_rating_source CXMS',
  'psf_rating Rezo',
  'NPS Rezo',
  'psf_rating_source Rezo',
  'nps_rating_source Rezo',
  'Difference',
  'Difference',
  'Difference',
  'Difference',
  'All Difference',
];

const storedSheets = new Map<string, XLSX.WorkSheet>();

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
    let hasAny = false;
    for (let c = 0; c < Math.min(10, maxHeaderCol || range.e.c + 1); c++) {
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

function colIdx(map: Map<string, number>, names: string[], fallback: number): number {
  for (const name of names) {
    const idx = map.get(name.toLowerCase());
    if (idx !== undefined) return idx;
  }
  return fallback;
}

function normalizeBlankToNull(val: string | number | boolean | null): string | number | boolean {
  if (val === null || val === undefined) return 'null';
  if (typeof val === 'string' && val.trim() === '') return 'null';
  return val;
}

function fixBadNps(val: string | number | boolean, displayText = ''): string | number | boolean {
  if (typeof val === 'number') {
    const intPart = Math.floor(val);
    if (intPart === 46241 || intPart === 37080) return 7;
  }
  const s = String(val).trim();
  const d = displayText.trim();
  const num = Number(s);
  if (s !== '' && !Number.isNaN(num)) {
    const intPart = Math.floor(num);
    if (intPart === 46241 || intPart === 37080) return 7;
  }
  if (/^(0?7[-\s/]?aug|aug[-\s/]?0?7)/i.test(s) || /^(0?7[-\s/]?aug|aug[-\s/]?0?7)/i.test(d)) {
    return 7;
  }
  return val;
}

function excelEqual(a: string | number | boolean, b: string | number | boolean): boolean {
  if (typeof a === 'string' && typeof b === 'string') {
    return a.trim().toLowerCase() === b.trim().toLowerCase();
  }
  if (typeof a === 'number' || typeof b === 'number') {
    const na = Number(a);
    const nb = Number(b);
    if (!Number.isNaN(na) && !Number.isNaN(nb) && String(a).trim() !== '' && String(b).trim() !== '') {
      return na === nb;
    }
  }
  return String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
}

function makeCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

function naCell(): XLSX.CellObject {
  return { t: 'e', v: 0x2a, w: '#N/A' };
}

function boolStr(b: boolean): string {
  return b ? 'TRUE' : 'FALSE';
}

interface ProcessedRow {
  r: number;
  uniqueKey: string;
  uniqueLower: string;
  contactPrefix: string;
  status: string;
  duplicateStatus: string;
  inRezo: boolean;
  cxmsPsf: string | number | boolean;
  cxmsNps: string | number | boolean;
  cxmsPsfSrc: string | number | boolean;
  cxmsNpsSrc: string | number | boolean;
  rezoPsf: string | number | boolean;
  rezoNps: string | number | boolean;
  rezoPsfSrc: string | number | boolean;
  rezoNpsSrc: string | number | boolean;
  diffPsf: boolean | null;
  diffNps: boolean | null;
  diffPsfSrc: boolean | null;
  diffNpsSrc: boolean | null;
  allDiff: string | null;
}

function computeCxmsRezo(cxmsId: string, rezoId: string, reqId: number) {
  const wsC = storedSheets.get(cxmsId);
  const wsR = storedSheets.get(rezoId);
  if (!wsC || !wsR) {
    throw new Error('CXMS ya Rezo file memory mein nahi mili. Dobara upload karein.');
  }

  const dimC = getSheetDimensionsFast(wsC);
  const dimR = getSheetDimensionsFast(wsR);
  if (dimC.lastRow < 2 || dimR.lastRow < 2) {
    throw new Error('CXMS ya Rezo file mein data rows nahi mili.');
  }

  self.postMessage({ reqId, type: 'progress', message: 'Indexing Rezo records...' });

  const rHdr = buildHeaderMap(wsR, dimR.lastCol);
  const rVinCol = colIdx(rHdr, ['vin number', 'vin'], 18);
  const rInvCol = colIdx(rHdr, ['invoice_number', 'dms transaction no'], 6);
  const rMobCol = colIdx(rHdr, ['called number', 'contact number'], 2);
  const rPsfCol = colIdx(rHdr, ['rating', 'psf rating'], 26);
  const rNpsCol = colIdx(rHdr, ['nps'], 27);
  const rPsfSrcCol = colIdx(rHdr, ['rating source', 'psf rating source'], 34);
  const rNpsSrcCol = colIdx(rHdr, ['nps source', 'nps rating source'], 35);

  const rezoMap = new Map<
    string,
    {
      psf: string | number | boolean;
      nps: string | number | boolean;
      psfSrc: string | number | boolean;
      npsSrc: string | number | boolean;
    }
  >();

  const rezoKeyCounts = new Map<string, number>();

  for (let r = 1; r < dimR.lastRow; r++) {
    const vin = String(getCellRaw(wsR, r, rVinCol) ?? '').trim();
    const inv = String(getCellRaw(wsR, r, rInvCol) ?? '').trim();
    const mob = String(getCellRaw(wsR, r, rMobCol) ?? '').trim().slice(0, 3);
    const keyLower = `${vin}${inv}${mob}`.toLowerCase();
    if (!keyLower) continue;
    rezoKeyCounts.set(keyLower, (rezoKeyCounts.get(keyLower) ?? 0) + 1);
    if (rezoMap.has(keyLower)) continue;

    const npsRaw = normalizeBlankToNull(getCellRaw(wsR, r, rNpsCol));
    const npsTxt = getCellDisplay(wsR, r, rNpsCol);
    rezoMap.set(keyLower, {
      psf: normalizeBlankToNull(getCellRaw(wsR, r, rPsfCol)),
      nps: fixBadNps(npsRaw, npsTxt),
      psfSrc: normalizeBlankToNull(getCellRaw(wsR, r, rPsfSrcCol)),
      npsSrc: normalizeBlankToNull(getCellRaw(wsR, r, rNpsSrcCol)),
    });
  }

  self.postMessage({ reqId, type: 'progress', message: 'Matching CXMS rows & checking duplicates...' });

  const cHdr = buildHeaderMap(wsC, dimC.lastCol);
  const cLeadId = colIdx(cHdr, ['psf lead id'], 0);
  const cCustName = colIdx(cHdr, ['customer name'], 1);
  const cMidName = colIdx(cHdr, ['middle name'], 2);
  const cLastName = colIdx(cHdr, ['last name'], 3);
  const cDealer = colIdx(cHdr, ['dealer code'], 4);
  const cInvDate = colIdx(cHdr, ['invoice date'], 5);
  const cParent = colIdx(cHdr, ['parent group'], 6);
  const cVin = colIdx(cHdr, ['vin'], 7);
  const cContact = colIdx(cHdr, ['contact number'], 8);
  const cCamp = colIdx(cHdr, ['campaign dps id'], 9);
  const cRegion = colIdx(cHdr, ['region'], 10);
  const cMiDate = colIdx(cHdr, ['mi insurance date'], 11);
  const cDms = colIdx(cHdr, ['dms transaction no'], 12);
  const cPsf = colIdx(cHdr, ['psf rating'], 13);
  const cNps1 = colIdx(cHdr, ['nps rating (1st)'], 14);
  const cNpsConf = colIdx(cHdr, ['nps rating (confirm)'], 15);
  const cPsfSrc = colIdx(cHdr, ['psf rating source'], 16);
  const cNpsSrc = colIdx(cHdr, ['nps rating source'], 17);
  const cDupFlag = colIdx(cHdr, ['duplicate flag'], 18);
  const cOverall = colIdx(cHdr, ['overall status'], 19);
  const cChatBot = colIdx(cHdr, ['chatbot response'], 20);
  const cRespSrc = colIdx(cHdr, ['response source'], 21);

  const keyRowIndices = new Map<string, number[]>();
  const rows: ProcessedRow[] = [];

  for (let r = 1; r < dimC.lastRow; r++) {
    const vin = String(getCellRaw(wsC, r, cVin) ?? '').trim();
    const dms = String(getCellRaw(wsC, r, cDms) ?? '').trim();
    const contact = String(getCellRaw(wsC, r, cContact) ?? '').trim();
    const contactPrefix = contact.slice(0, 3);
    const uniqueKey = `${vin}${dms}${contactPrefix}`;
    const uniqueLower = uniqueKey.toLowerCase();

    const list = keyRowIndices.get(uniqueLower);
    if (list) list.push(rows.length);
    else keyRowIndices.set(uniqueLower, [rows.length]);

    const cxmsPsf = normalizeBlankToNull(getCellRaw(wsC, r, cPsf));
    const npsConfRaw = getCellRaw(wsC, r, cNpsConf);
    const npsConfTxt = getCellDisplay(wsC, r, cNpsConf);
    const nps1Raw = getCellRaw(wsC, r, cNps1);
    const nps1Txt = getCellDisplay(wsC, r, cNps1);
    const useNps1 = npsConfRaw === null || npsConfTxt.toLowerCase() === 'null';
    const chosenNps = normalizeBlankToNull(useNps1 ? nps1Raw : npsConfRaw);
    const cxmsNps = fixBadNps(chosenNps, useNps1 ? nps1Txt : npsConfTxt);
    const cxmsPsfSrc = normalizeBlankToNull(getCellRaw(wsC, r, cPsfSrc));
    const cxmsNpsSrc = normalizeBlankToNull(getCellRaw(wsC, r, cNpsSrc));

    const rezoHit = rezoMap.get(uniqueLower);
    if (!rezoHit) {
      rows.push({
        r,
        uniqueKey,
        uniqueLower,
        contactPrefix,
        status: 'Not In Rezo',
        duplicateStatus: '-',
        inRezo: false,
        cxmsPsf,
        cxmsNps,
        cxmsPsfSrc,
        cxmsNpsSrc,
        rezoPsf: 'null',
        rezoNps: 'null',
        rezoPsfSrc: 'null',
        rezoNpsSrc: 'null',
        diffPsf: null,
        diffNps: null,
        diffPsfSrc: null,
        diffNpsSrc: null,
        allDiff: null,
      });
    } else {
      const diffPsf = excelEqual(cxmsPsf, rezoHit.psf);
      const diffNps = excelEqual(cxmsNps, rezoHit.nps);
      const diffPsfSrc = excelEqual(cxmsPsfSrc, rezoHit.psfSrc);
      const diffNpsSrc = excelEqual(cxmsNpsSrc, rezoHit.npsSrc);
      const allDiff = `${boolStr(diffPsf)}${boolStr(diffNps)}${boolStr(diffPsfSrc)}${boolStr(diffNpsSrc)}`;
      rows.push({
        r,
        uniqueKey,
        uniqueLower,
        contactPrefix,
        status: 'In Rezo',
        duplicateStatus: '-',
        inRezo: true,
        cxmsPsf,
        cxmsNps,
        cxmsPsfSrc,
        cxmsNpsSrc,
        rezoPsf: rezoHit.psf,
        rezoNps: rezoHit.nps,
        rezoPsfSrc: rezoHit.psfSrc,
        rezoNpsSrc: rezoHit.npsSrc,
        diffPsf,
        diffNps,
        diffPsfSrc,
        diffNpsSrc,
        allDiff,
      });
    }
  }

  // Assign Duplicate In CXMS + Duplicate True/False Cases
  const duplicateKeys: string[] = [];
  for (const [, indices] of keyRowIndices.entries()) {
    if (indices.length > 1) {
      duplicateKeys.push(rows[indices[0]].uniqueKey);
      const nonNullIndices = indices.filter(
        (idx) => String(rows[idx].cxmsPsf).toLowerCase() !== 'null'
      );
      if (nonNullIndices.length > 0) {
        const trueSet = new Set(nonNullIndices);
        for (const idx of indices) {
          rows[idx].status = 'Duplicate In CXMS';
          rows[idx].duplicateStatus = trueSet.has(idx)
            ? 'Duplicate True Cases'
            : 'Duplicate False Cases';
        }
      } else {
        // All duplicate rows have null PSF rating: keep the last one as True, others False
        const lastIdx = indices[indices.length - 1];
        for (const idx of indices) {
          rows[idx].status = 'Duplicate In CXMS';
          rows[idx].duplicateStatus =
            idx === lastIdx ? 'Duplicate True Cases' : 'Duplicate False Cases';
        }
      }
    }
  }

  duplicateKeys.sort((a, b) => a.localeCompare(b));

  let rezoDuplicateMatches = 0;
  for (const dk of duplicateKeys) {
    rezoDuplicateMatches += rezoKeyCounts.get(dk.toLowerCase()) ?? 0;
  }

  let rezoInCxmsCount = 0;
  for (const [rKey, rCnt] of rezoKeyCounts.entries()) {
    if (keyRowIndices.has(rKey)) {
      rezoInCxmsCount += rCnt;
    }
  }

  return {
    wsC,
    dimC,
    dimR,
    rows,
    duplicateKeys,
    rezoDuplicateMatches,
    rezoInCxmsCount,
    cols: {
      cLeadId,
      cCustName,
      cMidName,
      cLastName,
      cDealer,
      cInvDate,
      cParent,
      cVin,
      cContact,
      cCamp,
      cRegion,
      cMiDate,
      cDms,
      cNps1,
      cNpsConf,
      cDupFlag,
      cOverall,
      cChatBot,
      cRespSrc,
    },
  };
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
      const ws = wb.Sheets[wb.SheetNames[0]];
      if (!ws) throw new Error(`${fileName} mein koi worksheet nahi mili.`);
      storedSheets.set(id, ws);
      const { lastRow, lastCol } = getSheetDimensionsFast(ws);
      self.postMessage({
        reqId,
        type: 'result',
        data: {
          id,
          fileName,
          rowCount: Math.max(0, lastRow - 1),
          colCount: lastCol,
        } satisfies CxmsRezoFileMeta,
      });
      return;
    }

    if (msg.type === 'runReco') {
      const { cxmsId, rezoId, cxmsFileName, rezoFileName } = msg;
      const computed = computeCxmsRezo(cxmsId, rezoId, reqId);

      let inRezoCount = 0;
      let notInRezoCount = 0;
      let duplicateInCxmsCount = 0;
      let duplicateTrueCount = 0;
      let duplicateFalseCount = 0;
      let allTrueCount = 0;
      let mismatchRowsCount = 0;
      let psfFalseCount = 0;
      let npsFalseCount = 0;
      let psfSrcFalseCount = 0;
      let npsSrcFalseCount = 0;

      const issueRows: CxmsRezoIssueRow[] = [];
      const allDiffMap = new Map<string, number>();
      let filteredTotalCount = 0;
      const { wsC, cols, rows, dimR, duplicateKeys, rezoDuplicateMatches, rezoInCxmsCount } = computed;

      for (const row of rows) {
        if (row.status === 'In Rezo') inRezoCount += 1;
        else if (row.status === 'Not In Rezo') notInRezoCount += 1;
        else if (row.status === 'Duplicate In CXMS') {
          duplicateInCxmsCount += 1;
          if (row.duplicateStatus === 'Duplicate True Cases') duplicateTrueCount += 1;
          else duplicateFalseCount += 1;
        }

        if (row.inRezo) {
          if (row.allDiff === 'TRUETRUETRUETRUE') {
            allTrueCount += 1;
          } else {
            mismatchRowsCount += 1;
          }
          if (!row.diffPsf) psfFalseCount += 1;
          if (!row.diffNps) npsFalseCount += 1;
          if (!row.diffPsfSrc) psfSrcFalseCount += 1;
          if (!row.diffNpsSrc) npsSrcFalseCount += 1;
        }

        const passesUserFilter =
          row.status !== 'Not In Rezo' && row.duplicateStatus !== 'Duplicate False Cases';

        if (passesUserFilter) {
          filteredTotalCount += 1;
          const diffKey = row.allDiff ?? '#N/A';
          allDiffMap.set(diffKey, (allDiffMap.get(diffKey) ?? 0) + 1);
        }

        if (passesUserFilter && row.allDiff !== 'TRUETRUETRUETRUE') {
          const excelValues: string[] = [
            row.uniqueKey,
            row.status,
            row.duplicateStatus,
            getCellDisplay(wsC, row.r, cols.cLeadId),
            getCellDisplay(wsC, row.r, cols.cCustName),
            getCellDisplay(wsC, row.r, cols.cMidName),
            getCellDisplay(wsC, row.r, cols.cLastName),
            getCellDisplay(wsC, row.r, cols.cDealer),
            getCellDisplay(wsC, row.r, cols.cInvDate),
            getCellDisplay(wsC, row.r, cols.cParent),
            getCellDisplay(wsC, row.r, cols.cVin),
            getCellDisplay(wsC, row.r, cols.cContact),
            row.contactPrefix,
            getCellDisplay(wsC, row.r, cols.cCamp),
            getCellDisplay(wsC, row.r, cols.cRegion),
            getCellDisplay(wsC, row.r, cols.cMiDate),
            getCellDisplay(wsC, row.r, cols.cDms),
            getCellDisplay(wsC, row.r, cols.cNps1),
            getCellDisplay(wsC, row.r, cols.cNpsConf),
            getCellDisplay(wsC, row.r, cols.cDupFlag),
            getCellDisplay(wsC, row.r, cols.cOverall),
            getCellDisplay(wsC, row.r, cols.cChatBot),
            getCellDisplay(wsC, row.r, cols.cRespSrc),
            String(row.cxmsPsf),
            String(row.cxmsNps),
            String(row.cxmsPsfSrc),
            String(row.cxmsNpsSrc),
            row.inRezo ? String(row.rezoPsf) : '#N/A',
            row.inRezo ? String(row.rezoNps) : '#N/A',
            row.inRezo ? String(row.rezoPsfSrc) : '#N/A',
            row.inRezo ? String(row.rezoNpsSrc) : '#N/A',
            row.inRezo ? boolStr(Boolean(row.diffPsf)) : '#N/A',
            row.inRezo ? boolStr(Boolean(row.diffNps)) : '#N/A',
            row.inRezo ? boolStr(Boolean(row.diffPsfSrc)) : '#N/A',
            row.inRezo ? boolStr(Boolean(row.diffNpsSrc)) : '#N/A',
            row.allDiff ?? '#N/A',
          ];

          issueRows.push({
            rowNumber: row.r + 1,
            uniqueKey: row.uniqueKey,
            status: row.status,
            duplicateStatus: row.duplicateStatus,
            psfLeadId: getCellDisplay(wsC, row.r, cols.cLeadId),
            customerName: getCellDisplay(wsC, row.r, cols.cCustName),
            vin: getCellDisplay(wsC, row.r, cols.cVin),
            cxmsPsf: String(row.cxmsPsf),
            rezoPsf: row.inRezo ? String(row.rezoPsf) : '#N/A',
            diffPsf: row.diffPsf,
            cxmsNps: String(row.cxmsNps),
            rezoNps: row.inRezo ? String(row.rezoNps) : '#N/A',
            diffNps: row.diffNps,
            cxmsPsfSrc: String(row.cxmsPsfSrc),
            rezoPsfSrc: row.inRezo ? String(row.rezoPsfSrc) : '#N/A',
            diffPsfSrc: row.diffPsfSrc,
            cxmsNpsSrc: String(row.cxmsNpsSrc),
            rezoNpsSrc: row.inRezo ? String(row.rezoNpsSrc) : '#N/A',
            diffNpsSrc: row.diffNpsSrc,
            allDiff: row.allDiff ?? '#N/A',
            excelValues,
          });
        }
      }

      const allDiffSummary = Array.from(allDiffMap.entries())
        .map(([allDiff, count]) => ({ allDiff, count }))
        .sort((a, b) => b.count - a.count);

      self.postMessage({
        reqId,
        type: 'result',
        data: {
          cxmsFileName,
          rezoFileName,
          excelHeaders: MAIN_RECO_HEADERS,
          totalCxmsRows: rows.length,
          totalRezoRows: dimR.lastRow - 1,
          inRezoCount,
          notInRezoCount,
          duplicateInCxmsCount,
          duplicateUniqueKeysCount: duplicateKeys.length,
          duplicateTrueCount,
          duplicateFalseCount,
          allTrueCount,
          mismatchRowsCount,
          psfFalseCount,
          npsFalseCount,
          psfSrcFalseCount,
          npsSrcFalseCount,
          filteredTotalCount,
          rezoDuplicateMatches,
          rezoAfterRemovingDup: Math.max(0, dimR.lastRow - 1 - rezoDuplicateMatches),
          rezoInCxmsCount,
          allDiffSummary,
          issueRows,
        } satisfies CxmsRezoResult,
      });
      return;
    }

    if (msg.type === 'exportWorkbook') {
      const { cxmsId, rezoId } = msg;
      const computed = computeCxmsRezo(cxmsId, rezoId, reqId);
      const { wsC, cols, rows, duplicateKeys } = computed;

      self.postMessage({ reqId, type: 'progress', message: 'Building Main reco & Duplicate case sheets...' });

      const outData: (XLSX.CellObject | undefined)[][] = [];
      const headers = [
        'Unique',
        'Status',
        'Duplicate Status',
        'PSF Lead ID',
        'Customer Name',
        'Middle Name',
        'Last Name',
        'Dealer Code',
        'Invoice Date',
        'Parent Group',
        'VIN',
        'Contact Number',
        'Contact Number',
        'Campaign DPS ID',
        'Region',
        'MI Insurance Date',
        'DMS Transaction No',
        'NPS Rating (1st)',
        'NPS Rating (Confirm)',
        'Duplicate Flag',
        'Overall Status',
        'ChatBot Response',
        'Response Source',
        'psf_rating CXMS',
        'NPS CXMS',
        'psf_rating_source CXMS',
        'nps_rating_source CXMS',
        'psf_rating Rezo',
        'NPS Rezo',
        'psf_rating_source Rezo',
        'nps_rating_source Rezo',
        'Difference',
        'Difference',
        'Difference',
        'Difference',
        'All Difference',
      ];
      outData.push(headers.map((h) => makeCell(h)));

      const getOrig = (srcR: number, srcC: number): XLSX.CellObject | undefined => {
        const cell = wsC[XLSX.utils.encode_cell({ r: srcR, c: srcC })];
        return cell ? { ...cell } : undefined;
      };

      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        const outRow: (XLSX.CellObject | undefined)[] = new Array(36);
        outRow[0] = makeCell(row.uniqueKey);
        outRow[1] = makeCell(row.status);
        outRow[2] = makeCell(row.duplicateStatus);
        outRow[3] = getOrig(row.r, cols.cLeadId);
        outRow[4] = getOrig(row.r, cols.cCustName);
        outRow[5] = getOrig(row.r, cols.cMidName);
        outRow[6] = getOrig(row.r, cols.cLastName);
        outRow[7] = getOrig(row.r, cols.cDealer);
        outRow[8] = getOrig(row.r, cols.cInvDate);
        outRow[9] = getOrig(row.r, cols.cParent);
        outRow[10] = getOrig(row.r, cols.cVin);
        outRow[11] = getOrig(row.r, cols.cContact);
        outRow[12] = makeCell(row.contactPrefix);
        outRow[13] = getOrig(row.r, cols.cCamp);
        outRow[14] = getOrig(row.r, cols.cRegion);
        outRow[15] = getOrig(row.r, cols.cMiDate);
        outRow[16] = getOrig(row.r, cols.cDms);
        outRow[17] = getOrig(row.r, cols.cNps1);
        outRow[18] = getOrig(row.r, cols.cNpsConf);
        outRow[19] = getOrig(row.r, cols.cDupFlag);
        outRow[20] = getOrig(row.r, cols.cOverall);
        outRow[21] = getOrig(row.r, cols.cChatBot);
        outRow[22] = getOrig(row.r, cols.cRespSrc);

        outRow[23] = makeCell(row.cxmsPsf);
        outRow[24] = makeCell(row.cxmsNps);
        outRow[25] = makeCell(row.cxmsPsfSrc);
        outRow[26] = makeCell(row.cxmsNpsSrc);

        if (!row.inRezo) {
          for (let c = 27; c <= 35; c++) {
            outRow[c] = naCell();
          }
        } else {
          outRow[27] = makeCell(row.rezoPsf);
          outRow[28] = makeCell(row.rezoNps);
          outRow[29] = makeCell(row.rezoPsfSrc);
          outRow[30] = makeCell(row.rezoNpsSrc);
          outRow[31] = makeCell(Boolean(row.diffPsf));
          outRow[32] = makeCell(Boolean(row.diffNps));
          outRow[33] = makeCell(Boolean(row.diffPsfSrc));
          outRow[34] = makeCell(Boolean(row.diffNpsSrc));
          outRow[35] = makeCell(row.allDiff ?? '');
        }
        outData.push(outRow);
      }

      const outWs = XLSX.utils.aoa_to_sheet(outData, { dense: true } as XLSX.AOA2SheetOpts);

      const dupWs: XLSX.WorkSheet = {};
      for (let i = 0; i < duplicateKeys.length; i++) {
        dupWs[XLSX.utils.encode_cell({ r: i, c: 0 })] = makeCell(duplicateKeys[i]);
      }
      dupWs['!ref'] = XLSX.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: Math.max(0, duplicateKeys.length - 1), c: 0 },
      });

      const outWb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(outWb, outWs, 'Main reco');
      XLSX.utils.book_append_sheet(outWb, dupWs, 'Duplicate case');

      const bytes = XLSX.write(outWb, {
        type: 'array',
        bookType: 'xlsx',
        compression: true,
      }) as ArrayBuffer;
      self.postMessage(
        { reqId, type: 'result', data: bytes },
        { transfer: [bytes] } as unknown as WindowPostMessageOptions
      );
      return;
    }
  } catch (err) {
    self.postMessage({
      reqId,
      type: 'error',
      error: err instanceof Error ? err.message : 'CXMS vs Rezo processing failed.',
    });
  }
};
