import * as XLSX from 'xlsx';
import { CHANNELS } from './reconcile';

function makeSqsHeaders(): string[] {
  // 23 columns (A:W)
  const cols = new Array(23).fill('');
  cols[0] = 'ID'; // A - Lookup key
  cols[1] = 'Dealer'; // B
  cols[2] = 'Sample Month'; // C
  cols[3] = 'City'; // D
  cols[4] = 'Model'; // E
  cols[5] = 'Variant'; // F
  cols[6] = 'Source'; // G
  cols[7] = 'Region'; // H
  cols[8] = 'Zone'; // I
  cols[9] = 'Evaluator'; // J
  cols[10] = 'Score_1'; // K -> moves to V
  cols[11] = 'Remarks'; // L
  cols[12] = 'Score_2'; // M -> moves to W
  for (let i = 13; i < 23; i++) {
    cols[i] = `Extra_${i + 1}`;
  }
  return cols;
}

function makeRezoHeaders(): string[] {
  // 28 columns (A:AB)
  const cols = new Array(28).fill('');
  cols[0] = 'ID'; // A - Lookup key
  cols[1] = 'Dealer'; // B
  cols[2] = 'Sample Month'; // C
  for (let i = 3; i < 26; i++) {
    cols[i] = `Rezo_Col_${i + 1}`;
  }
  cols[26] = 'Rezo_Score_1'; // AA (col 27)
  cols[27] = 'Rezo_Score_2'; // AB (col 28)
  return cols;
}

export function createSampleBuffers(): { sqsBuffer: ArrayBuffer; rezoBuffer: ArrayBuffer } {
  const sqsWb = XLSX.utils.book_new();
  const rezoWb = XLSX.utils.book_new();

  const months = ['Jan-26', 'Feb-26', 'Mar-26'];

  for (const ch of CHANNELS) {
    const sqsRows: (string | number)[][] = [makeSqsHeaders()];
    const rezoRows: (string | number)[][] = [makeRezoHeaders()];

    const count = ch === 'Arena' ? 18 : ch === 'Nexa' ? 14 : 12;

    for (let i = 1; i <= count; i++) {
      const id = `${ch.toUpperCase()}-${1000 + i}`;
      const month = months[(i - 1) % months.length];
      const s1 = i % 5 === 0 ? '' : i % 2 === 0 ? 'Yes' : 'No';
      const s2 = i % 4 === 0 ? '' : String(80 + (i % 10));

      const sqsRow = new Array(23).fill('');
      sqsRow[0] = id;
      sqsRow[1] = `Dealer_${(i % 4) + 1}`;
      sqsRow[2] = month;
      sqsRow[10] = s1; // K
      sqsRow[11] = 'OK';
      sqsRow[12] = s2; // M
      sqsRows.push(sqsRow);

      // Skip last 2 in Rezo to simulate #N/A Not Found
      if (i <= count - 2) {
        const rezoRow = new Array(28).fill('');
        rezoRow[0] = id;
        rezoRow[1] = `Dealer_${(i % 4) + 1}`;
        rezoRow[2] = month;
        // Introduce intentional mismatch on every 6th row
        rezoRow[26] = i % 6 === 0 ? 'MismatchVal' : s1; // AA
        rezoRow[27] = i % 7 === 0 ? '999' : s2; // AB
        rezoRows.push(rezoRow);
      }
    }

    // Add 2 extra rows in Rezo only (to show SQS vs Rezo count difference)
    for (let j = 1; j <= 2; j++) {
      const extraRezo = new Array(28).fill('');
      extraRezo[0] = `${ch.toUpperCase()}-EXTRA-${j}`;
      extraRezo[1] = 'Dealer_Extra';
      extraRezo[2] = 'Mar-26';
      extraRezo[26] = 'Yes';
      extraRezo[27] = '90';
      rezoRows.push(extraRezo);
    }

    XLSX.utils.book_append_sheet(sqsWb, XLSX.utils.aoa_to_sheet(sqsRows), ch);
    XLSX.utils.book_append_sheet(rezoWb, XLSX.utils.aoa_to_sheet(rezoRows), ch);
  }

  const sqsArr = XLSX.write(sqsWb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  const rezoArr = XLSX.write(rezoWb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  return { sqsBuffer: sqsArr, rezoBuffer: rezoArr };
}
