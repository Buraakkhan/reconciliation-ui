import * as XLSX from 'xlsx';

export interface DailyPsfRowResult {
  rowNumber: number; // 1-based row number in final sheet (starts at 2)
  key: string; // Col B
  remark: string; // Col M
  psfFinal: string; // Col N
  npsFinal: string; // Col O
  psfLead: string; // Col P
  npsLead: string; // Col Q
  psfMatch: boolean | null; // Col R (null = #N/A)
  npsMatch: boolean | null; // Col S (null = #N/A)
  bothMatch: boolean | null; // Col T (=R=S, null = #N/A)
  hasAnyFalse: boolean;
  foundInLead: boolean;
}

export interface RemarkCountItem {
  remark: string;
  count: number;
  falseCount: number;
  notFoundCount: number;
}

export interface DailyPsfNpsResult {
  tableFileName: string;
  leadFileName: string;
  totalOriginalRows: number;
  finalRowsCount: number; // m
  nudgeRowsCount: number; // mvN
  psfFalseCount: number;
  npsFalseCount: number;
  bothMatchFalseCount: number;
  anyFalseRowsCount: number;
  notFoundLeadCount: number;
  remarkCounts: RemarkCountItem[];
  falseRows: DailyPsfRowResult[];
  allFinalRows: DailyPsfRowResult[];
  finalWorkbook: XLSX.WorkBook;
}

export interface ParsedDailyFile {
  fileName: string;
  workbook: XLSX.WorkBook;
  rowCount: number;
}

function getCellRaw(ws: XLSX.WorkSheet, r: number, c: number): string | number | boolean | null {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = ws[addr];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') {
    return null;
  }
  return cell.v as string | number | boolean;
}

function getLastRowInColB(ws: XLSX.WorkSheet): number {
  if (!ws['!ref']) return 0;
  const range = XLSX.utils.decode_range(ws['!ref']);
  let last = 0;
  for (let r = range.s.r; r <= range.e.r; r++) {
    const v = getCellRaw(ws, r, 1); // Col B (0-indexed 1)
    if (v !== null) {
      last = r + 1;
    }
  }
  return last;
}

function getMaxCol(ws: XLSX.WorkSheet): number {
  if (!ws['!ref']) return 0;
  const range = XLSX.utils.decode_range(ws['!ref']);
  return range.e.c + 1;
}

function txt(v: string | number | boolean | null | undefined): string {
  if (v === null || v === undefined) return '';
  return String(v);
}

function isOk(v: string | number | boolean | null | undefined): boolean {
  if (v === null || v === undefined) return false;
  const s = String(v).toLowerCase();
  return s.length > 0 && s !== 'null';
}

function fix7(v: string | number | boolean): string | number | boolean {
  if (typeof v === 'number') {
    const intPart = Math.floor(v);
    if (intPart === 46241 || intPart === 37080) return 7;
  }
  const s = String(v).trim();
  const num = Number(s);
  if (s !== '' && !Number.isNaN(num)) {
    const intPart = Math.floor(num);
    if (intPart === 46241 || intPart === 37080) return 7;
  }
  if (/^(0?7[-\s/]?aug|aug[-\s/]?0?7)/i.test(s)) return 7;
  return v;
}

function calcNps(
  g: string | number | boolean | null | undefined,
  h: string | number | boolean | null | undefined
): string | number | boolean {
  const hStr = txt(h).toLowerCase();
  let v: string | number | boolean | null | undefined = hStr === 'null' ? g : h;
  if (v === null || v === undefined || v === '') {
    v = 0;
  }
  return fix7(v);
}

function excelEqual(a: string | number | boolean, b: string | number | boolean): boolean {
  if (typeof a === 'string' && typeof b === 'string') {
    return a.toLowerCase() === b.toLowerCase();
  }
  return a === b;
}

function makeCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

export function parseDailyFile(fileName: string, buffer: ArrayBuffer): ParsedDailyFile {
  const workbook = XLSX.read(buffer, { type: 'array', cellNF: true });
  const firstSheetName = workbook.SheetNames[0];
  const ws = firstSheetName ? workbook.Sheets[firstSheetName] : undefined;
  const lastRow = ws ? getLastRowInColB(ws) : 0;
  return {
    fileName,
    workbook,
    rowCount: Math.max(0, lastRow - 1),
  };
}

export function runDailyPsfNps(
  tableFile: ParsedDailyFile,
  leadFile: ParsedDailyFile
): DailyPsfNpsResult {
  const wsTOrig = tableFile.workbook.Sheets[tableFile.workbook.SheetNames[0]];
  const wsY = leadFile.workbook.Sheets[leadFile.workbook.SheetNames[0]];

  if (!wsTOrig || !wsY) {
    throw new Error('Dono files mein kam se kam ek worksheet honi chahiye.');
  }

  const nY = getLastRowInColB(wsY);
  const n = getLastRowInColB(wsTOrig);

  if (n < 2) {
    throw new Error('Table file (PsfKaraBlasterFinalTable) mein data nahi mila.');
  }

  // 1) Read Yesterday Lead file (Col B = key, Col F = PSF, Col G & H = NPS)
  const dY = new Map<
    string,
    { psf: string | number | boolean; nps: string | number | boolean }
  >();
  for (let r = 1; r < nY; r++) {
    const k = txt(getCellRaw(wsY, r, 1));
    if (k.length > 0) {
      const kLower = k.toLowerCase();
      if (!dY.has(kLower)) {
        const psfRaw = getCellRaw(wsY, r, 5); // F
        const gRaw = getCellRaw(wsY, r, 6); // G
        const hRaw = getCellRaw(wsY, r, 7); // H
        dY.set(kLower, {
          psf: psfRaw === null ? 0 : psfRaw,
          nps: calcNps(gRaw, hRaw),
        });
      }
    }
  }

  // 2) Read Today's Table & compute NPS + reorder columns
  // Original cols: 0(A), 1(B), 2(C), 3(D), 4(E), 5(F=PSF), 6(G), 7(H), 8(I=orig I), 9(J=orig J)...
  // After inserting NPS at I, cutting F->K, cutting H(NPS)->K:
  // New layout A..J (0..9):
  // 0(A), 1(B), 2(C), 3(D), 4(E), 5(G_orig), 6(H_orig), 7(I_orig -> H=nudge col), 8(F_orig -> I=PSF), 9(NPS -> J)
  const maxColT = Math.max(10, getMaxCol(wsTOrig));
  const reorderedRows: (string | number | boolean | null)[][] = [];

  // Header row (r = 0)
  const origHeader: (string | number | boolean | null)[] = [];
  for (let c = 0; c < maxColT; c++) {
    origHeader.push(getCellRaw(wsTOrig, 0, c));
  }
  const newHeader = [
    origHeader[0],
    origHeader[1],
    origHeader[2],
    origHeader[3],
    origHeader[4],
    origHeader[6],
    origHeader[7],
    origHeader[8], // H = nudge wali column (orig I)
    origHeader[5], // I = PSF rating (orig F)
    'NPS', // J = NPS
    ...origHeader.slice(9),
  ];
  reorderedRows.push(newHeader);

  for (let r = 1; r < n; r++) {
    const orig: (string | number | boolean | null)[] = [];
    for (let c = 0; c < maxColT; c++) {
      orig.push(getCellRaw(wsTOrig, r, c));
    }
    const npsVal = calcNps(orig[6], orig[7]);
    const row = [
      orig[0],
      orig[1],
      orig[2],
      orig[3],
      orig[4],
      orig[6],
      orig[7],
      orig[8], // H
      orig[5], // I (PSF)
      npsVal, // J (NPS)
      ...orig.slice(9),
    ];
    reorderedRows.push(row);
  }

  // 3) Duplicate ID + H non-blank rows alag karo
  const cnt = new Map<string, number>();
  for (let r = 1; r < n; r++) {
    const k = txt(reorderedRows[r][1]);
    if (k.length > 0) {
      const kLower = k.toLowerCase();
      cnt.set(kLower, (cnt.get(kLower) ?? 0) + 1);
    }
  }

  const isMv = new Array<boolean>(n).fill(false);
  const dN = new Map<
    string,
    { psf: string | number | boolean | null; nps: string | number | boolean | null }
  >();
  const nudgeSheetRows: (string | number | boolean | null)[][] = [
    reorderedRows[0].slice(0, 10),
  ];
  let mvN = 0;

  for (let r = 1; r < n; r++) {
    const k = txt(reorderedRows[r][1]);
    if (k.length > 0) {
      const kLower = k.toLowerCase();
      const hVal = txt(reorderedRows[r][7]); // Col H
      if ((cnt.get(kLower) ?? 0) > 1 && hVal.length > 0) {
        isMv[r] = true;
        mvN += 1;
        nudgeSheetRows.push(reorderedRows[r].slice(0, 10));
        if (!dN.has(kLower)) {
          dN.set(kLower, {
            psf: reorderedRows[r][8], // I
            nps: reorderedRows[r][9], // J
          });
        }
      }
    }
  }

  // 4) K..T columns for remaining rows
  const finalSheetAoA: (XLSX.CellObject | undefined)[][] = [];
  const hdrCells: (XLSX.CellObject | undefined)[] = reorderedRows[0]
    .slice(0, 10)
    .map((v) => (v === null ? undefined : makeCell(v)));
  hdrCells[10] = hdrCells[8] ? { ...hdrCells[8] } : makeCell('PSF'); // K1 = I1
  hdrCells[11] = hdrCells[9] ? { ...hdrCells[9] } : makeCell('NPS'); // L1 = J1
  hdrCells[12] = makeCell('Remark'); // M1
  hdrCells[13] = makeCell('PSF Final'); // N1
  hdrCells[14] = makeCell('NPS Final'); // O1
  hdrCells[15] = makeCell('PSF Lead'); // P1
  hdrCells[16] = makeCell('NPS Lead'); // Q1
  hdrCells[17] = makeCell('PSF Match'); // R1
  hdrCells[18] = makeCell('NPS Match'); // S1
  hdrCells[19] = makeCell('Both Match'); // T1
  finalSheetAoA.push(hdrCells);

  const allFinalRows: DailyPsfRowResult[] = [];
  const falseRows: DailyPsfRowResult[] = [];
  const remarkMap = new Map<string, RemarkCountItem>();

  let psfFalseCount = 0;
  let npsFalseCount = 0;
  let bothMatchFalseCount = 0;
  let anyFalseRowsCount = 0;
  let notFoundLeadCount = 0;

  let excelRowIdx = 1; // 1-based index of final rows (starts at 2 for first data row)
  for (let r = 1; r < n; r++) {
    if (isMv[r]) continue;
    excelRowIdx += 1;

    const baseRow = reorderedRows[r];
    const k = txt(baseRow[1]);
    const kLower = k.toLowerCase();
    const iv = baseRow[8]; // I
    const jv = baseRow[9]; // J

    const nudgeHit = dN.get(kLower);
    let kv: string | number | boolean;
    let lv: string | number | boolean;
    if (nudgeHit) {
      kv = nudgeHit.psf === null ? 0 : nudgeHit.psf;
      lv = nudgeHit.nps === null ? 0 : nudgeHit.nps;
    } else {
      kv = 'null';
      lv = 'null';
    }
    lv = fix7(lv);

    const vI = isOk(iv);
    const vJ = isOk(jv);
    const vK = isOk(kv);
    const vL = isOk(lv);

    let rm = '';
    let useNudge = false;

    if (vI && vJ && vK && vL) {
      rm = 'Complete Nudge Priority';
      useNudge = true;
    } else if (
      vI &&
      vJ &&
      (txt(kv).toLowerCase() === 'excellent' || txt(kv).toLowerCase() === 'very good')
    ) {
      rm = 'Complete Initial Response';
      useNudge = false;
    } else if (vI && vJ) {
      rm = 'Complete Initial Response only';
      useNudge = false;
    } else if (vI && vK && vL) {
      rm = 'Complete Nudge Response';
      useNudge = true;
    } else if (vI && vK) {
      rm = 'Partial Nudge Priority';
      useNudge = true;
    } else if (vI) {
      rm = 'Partial Initial Response only';
      useNudge = false;
    } else if (vK && vL) {
      rm = 'Complete Nudge Response only';
      useNudge = true;
    } else if (vK) {
      rm = 'Partial Nudge Response only';
      useNudge = true;
    } else {
      rm = 'No Response';
      useNudge = true;
    }

    const nVal: string | number | boolean = useNudge ? kv : iv ?? '';
    const oVal: string | number | boolean = useNudge ? lv : jv ?? '';

    const leadHit = dY.get(kLower);
    let psfMatch: boolean | null = null;
    let npsMatch: boolean | null = null;
    let bothMatch: boolean | null = null;

    const rowCells: (XLSX.CellObject | undefined)[] = baseRow
      .slice(0, 10)
      .map((v) => (v === null ? undefined : makeCell(v)));
    rowCells[10] = makeCell(kv);
    rowCells[11] = makeCell(lv);
    rowCells[12] = makeCell(rm);
    rowCells[13] = makeCell(nVal);
    rowCells[14] = makeCell(oVal);

    if (leadHit) {
      rowCells[15] = makeCell(leadHit.psf);
      rowCells[16] = makeCell(leadHit.nps);

      psfMatch = excelEqual(leadHit.psf, nVal);
      npsMatch = excelEqual(leadHit.nps, oVal);
      bothMatch = psfMatch === npsMatch; // Excel =R2=S2

      rowCells[17] = makeCell(psfMatch);
      rowCells[18] = makeCell(npsMatch);
      rowCells[19] = makeCell(bothMatch);
    } else {
      notFoundLeadCount += 1;
      const naCell: XLSX.CellObject = { t: 'e', v: 0x2a, w: '#N/A' };
      rowCells[15] = { ...naCell };
      rowCells[16] = { ...naCell };
      rowCells[17] = { ...naCell };
      rowCells[18] = { ...naCell };
      rowCells[19] = { ...naCell };
    }

    finalSheetAoA.push(rowCells);

    if (psfMatch === false) psfFalseCount += 1;
    if (npsMatch === false) npsFalseCount += 1;
    if (bothMatch === false) bothMatchFalseCount += 1;
    const hasAnyFalse = psfMatch === false || npsMatch === false || bothMatch === false;
    if (hasAnyFalse) anyFalseRowsCount += 1;

    const rStat = remarkMap.get(rm) ?? {
      remark: rm,
      count: 0,
      falseCount: 0,
      notFoundCount: 0,
    };
    rStat.count += 1;
    if (hasAnyFalse) rStat.falseCount += 1;
    if (!leadHit) rStat.notFoundCount += 1;
    remarkMap.set(rm, rStat);

    const rowObj: DailyPsfRowResult = {
      rowNumber: excelRowIdx,
      key: k,
      remark: rm,
      psfFinal: txt(nVal),
      npsFinal: txt(oVal),
      psfLead: leadHit ? txt(leadHit.psf) : '#N/A',
      npsLead: leadHit ? txt(leadHit.nps) : '#N/A',
      psfMatch,
      npsMatch,
      bothMatch,
      hasAnyFalse,
      foundInLead: Boolean(leadHit),
    };

    allFinalRows.push(rowObj);
    if (hasAnyFalse) {
      falseRows.push(rowObj);
    }
  }

  // Build output workbook
  const outWb = XLSX.utils.book_new();
  const mainWs: XLSX.WorkSheet = {};
  for (let r = 0; r < finalSheetAoA.length; r++) {
    for (let c = 0; c < 20; c++) {
      const cell = finalSheetAoA[r][c];
      if (cell) {
        mainWs[XLSX.utils.encode_cell({ r, c })] = cell;
      }
    }
  }
  mainWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: Math.max(0, finalSheetAoA.length - 1), c: 19 },
  });
  const mainSheetName = tableFile.workbook.SheetNames[0] || 'Final';
  XLSX.utils.book_append_sheet(outWb, mainWs, mainSheetName);

  if (mvN > 0) {
    const nudgeWs = XLSX.utils.aoa_to_sheet(
      nudgeSheetRows.map((row) => row.map((v) => (v === null ? '' : v)))
    );
    XLSX.utils.book_append_sheet(outWb, nudgeWs, 'Nudge Rows');
  }

  const remarkCounts = Array.from(remarkMap.values()).sort((a, b) => b.count - a.count);

  return {
    tableFileName: tableFile.fileName,
    leadFileName: leadFile.fileName,
    totalOriginalRows: n - 1,
    finalRowsCount: n - 1 - mvN,
    nudgeRowsCount: mvN,
    psfFalseCount,
    npsFalseCount,
    bothMatchFalseCount,
    anyFalseRowsCount,
    notFoundLeadCount,
    remarkCounts,
    falseRows,
    allFinalRows,
    finalWorkbook: outWb,
  };
}

export function downloadDailyPsfFinal(result: DailyPsfNpsResult): void {
  const base = result.tableFileName.replace(/\.(csv|xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(result.finalWorkbook, `${base}_Final.xlsx`);
}
