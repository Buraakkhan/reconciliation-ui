import * as XLSX from 'xlsx';

export interface Parsed8PmFile {
  fileName: string;
  workbook: XLSX.WorkBook;
  rowCount: number;
  a1Value: string;
}

export interface Daily8PmRowResult {
  rowNumber: number;
  key: string;
  foundInSales: boolean;
  leadP: string; // old G
  salesR: string; // Sales AY
  matchU: boolean;
  leadQ: string; // NPS
  salesS: string; // Sales BB
  matchV: boolean;
  leadO: string; // last col
  salesT: string; // Sales BG
  matchW: boolean;
  hasFalse: boolean;
}

export interface Daily8PmResult {
  leadFileName: string;
  salesFileName: string;
  leadRowsCount: number;
  salesRowsCount: number;
  foundInSalesCount: number;
  notFoundInSalesCount: number;
  uFalseCount: number;
  vFalseCount: number;
  wFalseCount: number;
  totalFalseCells: number;
  mismatchRowsCount: number;
  pHeader: string;
  qHeader: string;
  oHeader: string;
  mismatchRows: Daily8PmRowResult[];
  reconciledLeadWorkbook: XLSX.WorkBook;
}

const SALES_ORIG_AY = 49; // 0-indexed before Col A insert -> 50 (AY=51) after insert
const SALES_ORIG_BB = 52; // 0-indexed before Col A insert -> 53 (BB=54) after insert
const SALES_ORIG_BG = 57; // 0-indexed before Col A insert -> 58 (BG=59) after insert

function getCellRaw(ws: XLSX.WorkSheet, r: number, c: number): string | number | boolean | null {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return null;
  return cell.v as string | number | boolean;
}

function getCellConcatVal(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
  return String(cell.v);
}

function fixBadNpsVal(
  val: string | number | boolean,
  displayText = ''
): string | number | boolean {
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
  if (
    /^(0?7[-\s/]?aug|aug[-\s/]?0?7)/i.test(s) ||
    /^(0?7[-\s/]?aug|aug[-\s/]?0?7)/i.test(d)
  ) {
    return 7;
  }
  return val;
}

function getCellText(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return String(cell.w);
  }
  return String(cell.v);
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

function makeCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

export function parse8PmFile(fileName: string, buffer: ArrayBuffer): Parsed8PmFile {
  const workbook = XLSX.read(buffer, { type: 'array', cellNF: true });
  const ws = workbook.Sheets[workbook.SheetNames[0]];
  if (!ws) {
    throw new Error(`${fileName} mein koi worksheet nahi mili.`);
  }
  const { lastRow } = getSheetDimensionsFast(ws);
  return {
    fileName,
    workbook,
    rowCount: Math.max(0, lastRow - 1),
    a1Value: getCellText(ws, 0, 0).trim(),
  };
}

export function runDaily8PmReco(
  leadFile: Parsed8PmFile,
  salesFile: Parsed8PmFile
): Daily8PmResult {
  const wsLead = leadFile.workbook.Sheets[leadFile.workbook.SheetNames[0]];
  const wsSales = salesFile.workbook.Sheets[salesFile.workbook.SheetNames[0]];

  if (!wsLead || !wsSales) {
    throw new Error('Dono files mein valid worksheet honi chahiye.');
  }

  if (
    leadFile.a1Value.toLowerCase() === 'u' ||
    salesFile.a1Value.toLowerCase() === 'u'
  ) {
    throw new Error(
      'Macro in files par pehle hi chal chuka hai (A1 = u). Original CSV/Excel files upload karein.'
    );
  }

  const dimLead = getSheetDimensionsFast(wsLead);
  const dimSales = getSheetDimensionsFast(wsSales);

  if (dimLead.lastRow < 3 || dimSales.lastRow < 3) {
    throw new Error('Kisi file mein data nahi mila.');
  }

  // 1) SALES: key = orig[15] & orig[6] (Q2 & H2 after Col A insert), blanks -> "null" on AY, BB, BG
  const salesMap = new Map<
    string,
    {
      ay: string | number | boolean;
      bb: string | number | boolean;
      bg: string | number | boolean;
    }
  >();

  for (let r = 1; r < dimSales.lastRow; r++) {
    const qVal = getCellConcatVal(wsSales, r, 15); // orig P -> Q
    const hVal = getCellConcatVal(wsSales, r, 6); // orig G -> H
    const keyLower = `${qVal}${hVal}`.toLowerCase();
    if (!salesMap.has(keyLower)) {
      const bbRaw = normalizeBlankToNull(getCellRaw(wsSales, r, SALES_ORIG_BB));
      const bbText = getCellText(wsSales, r, SALES_ORIG_BB);
      salesMap.set(keyLower, {
        ay: normalizeBlankToNull(getCellRaw(wsSales, r, SALES_ORIG_AY)),
        bb: fixBadNpsVal(bbRaw, bbText),
        bg: normalizeBlankToNull(getCellRaw(wsSales, r, SALES_ORIG_BG)),
      });
    }
  }

  // 2) LEAD: build transformed worksheet A..W (0..22)
  const outLeadWs: XLSX.WorkSheet = {};
  const leadCols = Math.max(15, dimLead.lastCol);

  // Header row (r = 0)
  // Before Col G & I cut:
  // 0(u), 1..6(orig 0..5), 7(orig 6=H), 8(orig 7=I), 9(NPS), 10..15(orig 8..13), 16(orig 14=last)
  // After cutting G(6 -> orig 5) & I(8 -> NPS) to end:
  // 0(u), 1..5(orig 0..4), 6(orig 6), 7(orig 7), 8..13(orig 8..13), 14(O = orig 14), 15(P = orig 5), 16(Q = NPS)
  const pHeader = getCellText(wsLead, 0, 5) || 'P';
  const qHeader = 'NPS';
  const oHeader = getCellText(wsLead, 0, 14) || 'O';

  const setOutCell = (r: number, c: number, cell: XLSX.CellObject | undefined) => {
    if (cell) outLeadWs[XLSX.utils.encode_cell({ r, c })] = cell;
  };

  setOutCell(0, 0, makeCell('u'));
  for (let i = 0; i <= 4; i++) {
    const cObj = wsLead[XLSX.utils.encode_cell({ r: 0, c: i })];
    if (cObj) setOutCell(0, i + 1, { ...cObj });
  }
  for (let i = 6; i <= 13; i++) {
    const cObj = wsLead[XLSX.utils.encode_cell({ r: 0, c: i })];
    if (cObj) setOutCell(0, i, { ...cObj });
  }
  const hdrO = wsLead[XLSX.utils.encode_cell({ r: 0, c: 14 })];
  if (hdrO) setOutCell(0, 14, { ...hdrO });
  const hdrP = wsLead[XLSX.utils.encode_cell({ r: 0, c: 5 })];
  if (hdrP) setOutCell(0, 15, { ...hdrP });
  setOutCell(0, 16, makeCell('NPS'));
  setOutCell(0, 17, makeCell(pHeader)); // R1 = P1
  setOutCell(0, 18, makeCell(qHeader)); // S1 = Q1
  setOutCell(0, 19, makeCell(oHeader)); // T1 = O1
  setOutCell(0, 20, makeCell('D')); // U1
  setOutCell(0, 21, makeCell('D')); // V1
  setOutCell(0, 22, makeCell('D')); // W1

  let foundInSalesCount = 0;
  let notFoundInSalesCount = 0;
  let uFalseCount = 0;
  let vFalseCount = 0;
  let wFalseCount = 0;
  let totalFalseCells = 0;
  const mismatchRows: Daily8PmRowResult[] = [];

  for (let r = 1; r < dimLead.lastRow; r++) {
    const key = `${getCellConcatVal(wsLead, r, 0)}${getCellConcatVal(wsLead, r, 2)}`; // orig A & orig C (B2 & D2)
    const keyLower = key.toLowerCase();

    // NPS = IF(I2="null", H2, I2), FixBadNps (46241 / 37080 / 7-Aug -> 7)
    const hRaw = getCellRaw(wsLead, r, 6);
    const iRaw = getCellRaw(wsLead, r, 7);
    const hText = getCellText(wsLead, r, 6).trim();
    const iText = getCellText(wsLead, r, 7).trim();
    const useH = iText.toLowerCase() === 'null';
    const rawChosen: string | number | boolean = useH
      ? hRaw === null
        ? 0
        : hRaw
      : iRaw === null
      ? 0
      : iRaw;
    const chosenText = useH ? hText : iText;
    const npsVal = fixBadNpsVal(rawChosen, chosenText);

    const pVal: string | number | boolean = getCellRaw(wsLead, r, 5) ?? '';
    const oVal: string | number | boolean = normalizeBlankToNull(getCellRaw(wsLead, r, 14));

    const salesHit = salesMap.get(keyLower);
    if (salesHit) foundInSalesCount += 1;
    else notFoundInSalesCount += 1;

    const rVal: string | number | boolean = salesHit ? salesHit.ay : 'null';
    const sVal: string | number | boolean = salesHit ? salesHit.bb : 'null';
    const tVal: string | number | boolean = salesHit ? salesHit.bg : 'null';

    const uMatch = excelEqual(rVal, pVal);
    const vMatch = excelEqual(sVal, npsVal);
    const wMatch = excelEqual(tVal, oVal);

    if (!uMatch) uFalseCount += 1;
    if (!vMatch) vFalseCount += 1;
    if (!wMatch) wFalseCount += 1;
    const rowFalse = (!uMatch ? 1 : 0) + (!vMatch ? 1 : 0) + (!wMatch ? 1 : 0);
    totalFalseCells += rowFalse;

    if (rowFalse > 0) {
      mismatchRows.push({
        rowNumber: r + 1,
        key,
        foundInSales: Boolean(salesHit),
        leadP: String(pVal),
        salesR: String(rVal),
        matchU: uMatch,
        leadQ: String(npsVal),
        salesS: String(sVal),
        matchV: vMatch,
        leadO: String(oVal),
        salesT: String(tVal),
        matchW: wMatch,
        hasFalse: true,
      });
    }

    // Write output row
    setOutCell(r, 0, makeCell(key));
    for (let i = 0; i <= 4; i++) {
      const cObj = wsLead[XLSX.utils.encode_cell({ r, c: i })];
      if (cObj) setOutCell(r, i + 1, { ...cObj });
    }
    for (let i = 6; i <= 13; i++) {
      const cObj = wsLead[XLSX.utils.encode_cell({ r, c: i })];
      if (cObj) setOutCell(r, i, { ...cObj });
    }
    setOutCell(r, 14, makeCell(oVal));
    const pCell = wsLead[XLSX.utils.encode_cell({ r, c: 5 })];
    if (pCell) setOutCell(r, 15, { ...pCell });
    setOutCell(r, 16, makeCell(npsVal));
    setOutCell(r, 17, makeCell(rVal));
    setOutCell(r, 18, makeCell(sVal));
    setOutCell(r, 19, makeCell(tVal));
    setOutCell(r, 20, makeCell(uMatch));
    setOutCell(r, 21, makeCell(vMatch));
    setOutCell(r, 22, makeCell(wMatch));
  }

  outLeadWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: dimLead.lastRow - 1, c: Math.max(22, leadCols + 7) },
  });

  const outWb = XLSX.utils.book_new();
  const sheetName = leadFile.workbook.SheetNames[0] || 'Lead';
  XLSX.utils.book_append_sheet(outWb, outLeadWs, sheetName);

  return {
    leadFileName: leadFile.fileName,
    salesFileName: salesFile.fileName,
    leadRowsCount: dimLead.lastRow - 1,
    salesRowsCount: dimSales.lastRow - 1,
    foundInSalesCount,
    notFoundInSalesCount,
    uFalseCount,
    vFalseCount,
    wFalseCount,
    totalFalseCells,
    mismatchRowsCount: mismatchRows.length,
    pHeader,
    qHeader,
    oHeader,
    mismatchRows,
    reconciledLeadWorkbook: outWb,
  };
}

export function download8PmReconciledLead(result: Daily8PmResult): void {
  const base = result.leadFileName.replace(/\.(csv|xlsx|xlsm|xls)$/i, '');
  XLSX.writeFile(result.reconciledLeadWorkbook, `${base}_8PM_Reco.xlsx`);
}
