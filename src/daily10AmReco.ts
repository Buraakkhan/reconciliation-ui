import * as XLSX from 'xlsx';

export interface Parsed10AmFile {
  fileName: string;
  workbook: XLSX.WorkBook;
  rowCount: number;
  a1Value: string;
}

export interface DuplicateMatchRow {
  rowNumber: number;
  key: string;
  matchedInDup: boolean;
}

export interface Daily10AmResult {
  todayFileName: string;
  dupFileName: string;
  karaFileName: string;
  todayTotalRows: number;
  todayDuplicateFound: number;
  todayCleanRows: number;
  dupTotalRows: number;
  karaTotalRows: number;
  karaDuplicateFound: number;
  karaCleanRows: number;
  todayMatches: DuplicateMatchRow[];
  karaMatches: DuplicateMatchRow[];
  resultWorkbook: XLSX.WorkBook;
}

function getCellText(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return String(cell.w);
  }
  return String(cell.v);
}

function getCellConcatVal(ws: XLSX.WorkSheet, r: number, c: number): string {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === '') return '';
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

function makeCell(val: string | number | boolean): XLSX.CellObject {
  if (typeof val === 'number') return { t: 'n', v: val };
  if (typeof val === 'boolean') return { t: 'b', v: val };
  return { t: 's', v: val };
}

export function parse10AmFile(fileName: string, buffer: ArrayBuffer): Parsed10AmFile {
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

export function runDaily10AmReco(
  todayFile: Parsed10AmFile,
  dupFile: Parsed10AmFile,
  karaFile: Parsed10AmFile
): Daily10AmResult {
  const wsToday = todayFile.workbook.Sheets[todayFile.workbook.SheetNames[0]];
  const wsDup = dupFile.workbook.Sheets[dupFile.workbook.SheetNames[0]];
  const wsKara = karaFile.workbook.Sheets[karaFile.workbook.SheetNames[0]];

  if (!wsToday || !wsDup || !wsKara) {
    throw new Error('Teeno files mein valid worksheet honi chahiye.');
  }

  if (
    todayFile.a1Value.toLowerCase() === 'u' ||
    dupFile.a1Value.toLowerCase() === 'u' ||
    karaFile.a1Value.toLowerCase() === 'u'
  ) {
    throw new Error(
      'Macro in files par pehle hi chal chuka hai (A1 = u). Original CSV/Excel files upload karein.'
    );
  }

  const dimToday = getSheetDimensionsFast(wsToday);
  const dimDup = getSheetDimensionsFast(wsDup);
  const dimKara = getSheetDimensionsFast(wsKara);

  if (dimToday.lastRow < 2 || dimKara.lastRow < 2) {
    throw new Error('Today lead ya Kara file mein data nahi mila.');
  }

  // 1) DUPLICATE VIN report: insert Col A ("u"), key = origColA & origColB (which become B & C)
  const dupSet = new Map<string, string>(); // lowerKey -> originalKey
  const outDupWs: XLSX.WorkSheet = {};
  outDupWs[XLSX.utils.encode_cell({ r: 0, c: 0 })] = makeCell('u');
  for (let c = 0; c < dimDup.lastCol; c++) {
    const cell = wsDup[XLSX.utils.encode_cell({ r: 0, c })];
    if (cell) outDupWs[XLSX.utils.encode_cell({ r: 0, c: c + 1 })] = { ...cell };
  }

  for (let r = 1; r < dimDup.lastRow; r++) {
    const bVal = getCellConcatVal(wsDup, r, 0); // orig Col A -> B
    const cVal = getCellConcatVal(wsDup, r, 1); // orig Col B -> C
    const key = `${bVal}${cVal}`;
    const keyLower = key.toLowerCase();
    if (!dupSet.has(keyLower)) {
      dupSet.set(keyLower, key);
    }
    outDupWs[XLSX.utils.encode_cell({ r, c: 0 })] = makeCell(key);
    for (let c = 0; c < dimDup.lastCol; c++) {
      const cell = wsDup[XLSX.utils.encode_cell({ r, c })];
      if (cell) outDupWs[XLSX.utils.encode_cell({ r, c: c + 1 })] = { ...cell };
    }
  }
  outDupWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: Math.max(0, dimDup.lastRow - 1), c: dimDup.lastCol },
  });

  // 2) TODAY lead: insert Col A ("u" = origA & origF -> B & G), insert Col B ("s" = VLOOKUP)
  const outTodayWs: XLSX.WorkSheet = {};
  outTodayWs[XLSX.utils.encode_cell({ r: 0, c: 0 })] = makeCell('u');
  outTodayWs[XLSX.utils.encode_cell({ r: 0, c: 1 })] = makeCell('s');
  for (let c = 0; c < dimToday.lastCol; c++) {
    const cell = wsToday[XLSX.utils.encode_cell({ r: 0, c })];
    if (cell) outTodayWs[XLSX.utils.encode_cell({ r: 0, c: c + 2 })] = { ...cell };
  }

  let todayDuplicateFound = 0;
  const todayMatches: DuplicateMatchRow[] = [];

  for (let r = 1; r < dimToday.lastRow; r++) {
    const bVal = getCellConcatVal(wsToday, r, 0); // orig Col A -> B (then C)
    const gVal = getCellConcatVal(wsToday, r, 5); // orig Col F -> G (then H)
    const key = `${bVal}${gVal}`;
    const hit = dupSet.get(key.toLowerCase());

    outTodayWs[XLSX.utils.encode_cell({ r, c: 0 })] = makeCell(key);
    if (hit !== undefined) {
      todayDuplicateFound += 1;
      outTodayWs[XLSX.utils.encode_cell({ r, c: 1 })] = makeCell(hit);
      todayMatches.push({ rowNumber: r + 1, key, matchedInDup: true });
    } else {
      outTodayWs[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 'e', v: 0x2a, w: '#N/A' };
    }

    for (let c = 0; c < dimToday.lastCol; c++) {
      const cell = wsToday[XLSX.utils.encode_cell({ r, c })];
      if (cell) outTodayWs[XLSX.utils.encode_cell({ r, c: c + 2 })] = { ...cell };
    }
  }
  outTodayWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: dimToday.lastRow - 1, c: dimToday.lastCol + 1 },
  });

  // 3) KARA Blaster: insert Col A ("u" = origA & origD -> B & E), insert Col B ("s" = VLOOKUP)
  const outKaraWs: XLSX.WorkSheet = {};
  outKaraWs[XLSX.utils.encode_cell({ r: 0, c: 0 })] = makeCell('u');
  outKaraWs[XLSX.utils.encode_cell({ r: 0, c: 1 })] = makeCell('s');
  for (let c = 0; c < dimKara.lastCol; c++) {
    const cell = wsKara[XLSX.utils.encode_cell({ r: 0, c })];
    if (cell) outKaraWs[XLSX.utils.encode_cell({ r: 0, c: c + 2 })] = { ...cell };
  }

  let karaDuplicateFound = 0;
  const karaMatches: DuplicateMatchRow[] = [];

  for (let r = 1; r < dimKara.lastRow; r++) {
    const bVal = getCellConcatVal(wsKara, r, 0); // orig Col A -> B (then C)
    const eVal = getCellConcatVal(wsKara, r, 3); // orig Col D -> E (then F)
    const key = `${bVal}${eVal}`;
    const hit = dupSet.get(key.toLowerCase());

    outKaraWs[XLSX.utils.encode_cell({ r, c: 0 })] = makeCell(key);
    if (hit !== undefined) {
      karaDuplicateFound += 1;
      outKaraWs[XLSX.utils.encode_cell({ r, c: 1 })] = makeCell(hit);
      karaMatches.push({ rowNumber: r + 1, key, matchedInDup: true });
    } else {
      outKaraWs[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 'e', v: 0x2a, w: '#N/A' };
    }

    for (let c = 0; c < dimKara.lastCol; c++) {
      const cell = wsKara[XLSX.utils.encode_cell({ r, c })];
      if (cell) outKaraWs[XLSX.utils.encode_cell({ r, c: c + 2 })] = { ...cell };
    }
  }
  outKaraWs['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: dimKara.lastRow - 1, c: dimKara.lastCol + 1 },
  });

  // Combine all 3 sheets into 1 Excel workbook
  const outWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(outWb, outTodayWs, 'Today Lead');
  XLSX.utils.book_append_sheet(outWb, outDupWs, 'Duplicate VIN');
  XLSX.utils.book_append_sheet(outWb, outKaraWs, 'Kara Blaster');

  const todayTotalRows = dimToday.lastRow - 1;
  const dupTotalRows = Math.max(0, dimDup.lastRow - 1);
  const karaTotalRows = dimKara.lastRow - 1;

  return {
    todayFileName: todayFile.fileName,
    dupFileName: dupFile.fileName,
    karaFileName: karaFile.fileName,
    todayTotalRows,
    todayDuplicateFound,
    todayCleanRows: todayTotalRows - todayDuplicateFound,
    dupTotalRows,
    karaTotalRows,
    karaDuplicateFound,
    karaCleanRows: karaTotalRows - karaDuplicateFound,
    todayMatches,
    karaMatches,
    resultWorkbook: outWb,
  };
}

export function download10AmRecoWorkbook(result: Daily10AmResult): void {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, '0');
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const yyyy = now.getFullYear();
  XLSX.writeFile(result.resultWorkbook, `Daily_10AM_Reco_Result_${dd}-${mm}-${yyyy}.xlsx`);
}
