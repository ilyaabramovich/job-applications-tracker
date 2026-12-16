type TrackedRowEntry<TRow extends unknown[]> = {
  /** Zero-based index within the dataMatrix (excluding the header row), or `null` for pending appends. */
  rowIndex: number | null;
  /** Mutable row values backed by the sheet matrix or pending append queue. */
  row: TRow;
};

/** Inclusive [start, end] zero-based row indices. */
type IndexRange = [number, number];

/**
 * Batches contiguous dirty rows from a data matrix and writes them to a Google Sheet
 * in minimal `setValues` API calls, then clears `dirtyRowIndices`.
 */
function flushDirtyRows<TRow extends unknown[]>(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  dataMatrix: TRow[],
  dirtyRowIndices: Set<number>,
  numCols: TRow['length'],
  headerOffset: number = 2
): void {
  if (dataMatrix.length === 0 || dirtyRowIndices.size === 0 || numCols <= 0) {
    return;
  }

  const validIndices: number[] = [];
  for (const rowIndex of dirtyRowIndices) {
    if (rowIndex >= 0 && rowIndex < dataMatrix.length) {
      validIndices.push(rowIndex);
    }
  }

  for (const [start, end] of groupContiguousRanges(validIndices)) {
    const slice = dataMatrix.slice(start, end + 1);
    sheet.getRange(start + headerOffset, 1, slice.length, numCols).setValues(slice);
  }

  dirtyRowIndices.clear();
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
function loadSheet(
  sheetName: string,
  spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet = SpreadsheetApp.getActiveSpreadsheet()
): GoogleAppsScript.Spreadsheet.Sheet {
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

  if (lastRow <= 1) {
    return [];
  }

  const cells: unknown[][] = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  return cells.map(parseRow);
}

function toCellString(value: unknown): string {
  return value == null ? '' : String(value);
}

function toCellDate(value: unknown): SheetDate | string {
  return value instanceof Date ? value : toCellString(value);
}

function toCellNumber(value: unknown): number {
  const n = Number(value);
  return Number.isFinite(n) ? n : 0;
}

/**
 * Converts raw cells into a typed row, matching each cell to its converter by column name.
 */
function parseCells<Names extends readonly string[], Shape extends Record<Names[number], unknown>>(
  names: Names,
  cells: unknown[],
  convert: { [K in Names[number]]: (value: unknown) => Shape[K] }
): RowOf<Names, Shape> {
  // Cast is safe: element i comes from convert[names[i]], which is exactly what RowOf describes.
  return names.map((name: Names[number], i) => convert[name](cells[i])) as RowOf<Names, Shape>;
}

function parseEmailLogRow(cells: unknown[]): EmailLogRow {
  return parseCells<typeof EMAIL_LOG_COLUMN_NAMES, EmailLogShape>(EMAIL_LOG_COLUMN_NAMES, cells, {
    DATE: toCellDate,
    COMPANY: toCellString,
    ROLE: toCellString,
    SUBJECT: toCellString,
    STATUS: toCellString,
    SENDER: toCellString,
    LINK: toCellString,
    THREAD_ID: toCellString,
    KEY: toCellString,
  });
}

function parseApplicationRow(cells: unknown[]): ApplicationRow {
  return parseCells<typeof APPLICATIONS_COLUMN_NAMES, ApplicationShape>(APPLICATIONS_COLUMN_NAMES, cells, {
    FIRST_DATE: toCellDate,
    LATEST_DATE: toCellDate,
    COMPANY: toCellString,
    ROLE: toCellString,
    HIGHEST_STAGE: toCellString,
    STATUS: toCellString,
    MSG_COUNT: toCellNumber,
    LATEST_SUBJECT: toCellString,
    LINK: toCellString,
    THREAD_ID: toCellString,
    KEY: toCellString,
  });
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

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, numCols).setValues(rows);
}