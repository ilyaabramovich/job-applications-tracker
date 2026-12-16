/** 1-based sheet row of the first data row (row 1 is the header). */
const FIRST_DATA_ROW = 2;

/** Inclusive [start, end] zero-based row indices. */
type IndexRange = [number, number];

/**
 * Writes updated rows (keyed by zero-based data row index) to a sheet,
 * batching contiguous indices into one `setValues` call each.
 */
function writeUpdatedRows<TRow extends unknown[]>(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  updated: ReadonlyMap<number, TRow>,
  numCols: TRow['length']
): void {
  for (const [start, end] of groupContiguousRanges([...updated.keys()])) {
    const rows: TRow[] = [];
    // Every index in a contiguous range is a key of `updated`.
    for (let i = start; i <= end; i++) rows.push(escapeFormulaCells(updated.get(i)!));
    sheet.getRange(start + FIRST_DATA_ROW, 1, rows.length, numCols).setValues(rows);
  }
}

/**
 * Deduplicates, sorts, and merges consecutive integers into inclusive [start, end] ranges.
 */
function groupContiguousRanges(indices: number[]): IndexRange[] {
  if (indices.length === 0) return [];

  const sorted = [...new Set(indices)].sort((a, b) => a - b);

  const ranges: IndexRange[] = [[sorted[0], sorted[0]]];

  for (let i = 1; i < sorted.length; i++) {
    const current = sorted[i];
    const lastRange = ranges[ranges.length - 1];

    if (current === lastRange[1] + 1) {
      lastRange[1] = current;
    } else {
      ranges.push([current, current]);
    }
  }

  return ranges;
}

/**
 * Retrieves a sheet by name from the active spreadsheet.
 *
 * @throws {Error} If no active spreadsheet exists or the named sheet is not found.
 */
function getSheet(sheetName: string): GoogleAppsScript.Spreadsheet.Sheet {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('No active spreadsheet found.');
  }

  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Sheet not found: "${sheetName}"`);
  }

  return sheet;
}

/**
 * Reads all non-header rows from a sheet, returning an empty array if only headers exist.
 */
function readSheetRows<TRow extends unknown[]>(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  numCols: TRow['length'],
  parseRow: (cells: unknown[]) => TRow
): TRow[] {
  const lastRow = sheet.getLastRow();

  if (lastRow < FIRST_DATA_ROW) {
    return [];
  }

  const cells: unknown[][] = sheet.getRange(FIRST_DATA_ROW, 1, lastRow - FIRST_DATA_ROW + 1, numCols).getValues();
  return cells.map(parseRow);
}

/**
 * Appends a 2D array of rows to the bottom of a sheet if non-empty.
 */
function appendRows<TRow extends unknown[]>(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  rows: TRow[],
  numCols: TRow['length']
): void {
  if (rows.length === 0) {
    return;
  }

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, numCols).setValues(rows.map(escapeFormulaCells));
}

const FORMULA_PREFIX = /^[=+\-@\t\r]/;

/**
 * Prefixes `'` to string cells Sheets would parse as formulas, so email-derived text
 * (subjects, senders, names) is always stored as plain text. Every sheet write must go through this.
 */
function escapeFormulaCells<TRow extends unknown[]>(row: TRow): TRow {
  return row.map((cell) => (typeof cell === 'string' && FORMULA_PREFIX.test(cell) ? `'${cell}` : cell)) as TRow;
}