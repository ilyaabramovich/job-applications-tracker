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
    MESSAGE_COUNT: toCellNumber,
    LATEST_SUBJECT: toCellString,
    LINK: toCellString,
    THREAD_ID: toCellString,
  });
}

/**
 * Builds a row tuple from named values, so cells can't be put in the wrong column.
 * Inverse of `parseCells`.
 */
function toRow<Names extends readonly string[], Shape extends Record<Names[number], unknown>>(
  names: Names,
  values: Shape
): RowOf<Names, Shape> {
  // Cast is safe: element i is values[names[i]], which is exactly what RowOf describes.
  return names.map((name: Names[number]) => values[name]) as RowOf<Names, Shape>;
}

function toEmailLogRow(values: EmailLogShape): EmailLogRow {
  return toRow(EMAIL_LOG_COLUMN_NAMES, values);
}

function toApplicationRow(values: ApplicationShape): ApplicationRow {
  return toRow(APPLICATIONS_COLUMN_NAMES, values);
}

function toStatusHistoryRow(values: StatusHistoryShape): StatusHistoryRow {
  return toRow(STATUS_HISTORY_COLUMN_NAMES, values);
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