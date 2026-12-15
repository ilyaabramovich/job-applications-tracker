/**
 * @typedef {Object} TrackedRowEntry
 * @property {boolean} dirty - Whether the row has unsaved changes.
 * @property {number} rowIndex - Zero-based index within the dataMatrix (excluding the header row).
 */

/**
 * @typedef {[number, number]} IndexRange - Inclusive [start, end] zero-based row indices.
 */

/**
 * Batches contiguous dirty rows from a data matrix and writes them to a Google Sheet
 * in minimal `setValues` API calls.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet.
 * @param {any[][]} dataMatrix - 2D array of row values (zero-based, excluding header row).
 * @param {Iterable<TrackedRowEntry>} entriesIterable - Collection of entries tracking dirty row indices.
 * @param {number} [numCols=dataMatrix[0]?.length ?? 0] - Number of columns to write per range.
 * @param {number} [headerOffset=2] - 1-based sheet row offset (defaults to 2 for a single header row).
 * @returns {number} The number of dirty rows flushed to the sheet.
 */
function flushDirtyRows(
  sheet,
  dataMatrix,
  entriesIterable,
  numCols = dataMatrix[0]?.length ?? 0,
  headerOffset = 2
) {
  if (!sheet || !dataMatrix?.length || !entriesIterable || numCols <= 0) {
    return 0;
  }

  const dirtyIndices = Array.from(entriesIterable)
    .filter((entry) => entry?.dirty && entry.rowIndex >= 0 && entry.rowIndex < dataMatrix.length)
    .map((entry) => entry.rowIndex);

  const ranges = groupContiguousRanges(dirtyIndices);
  let flushedCount = 0;

  for (const [start, end] of ranges) {
    const slice = dataMatrix.slice(start, end + 1);
    sheet.getRange(start + headerOffset, 1, slice.length, numCols).setValues(slice);
    flushedCount += slice.length;
  }

  return flushedCount;
}

/**
 * Deduplicates, sorts, and merges consecutive integers into inclusive [start, end] ranges.
 *
 * @param {number[]} indices - Unsorted list of zero-based indices (may contain duplicates).
 * @returns {IndexRange[]} Sorted list of inclusive [start, end] index pairs.
 */
function groupContiguousRanges(indices) {
  const sorted = [...new Set(indices)].sort((a, b) => a - b);
  if (sorted.length === 0) return [];

  /** @type {IndexRange[]} */
  const ranges = [[sorted[0], sorted[0]]];

  for (let i = 1; i < sorted.length; i++) {
    const current = sorted[i];
    const lastRange = ranges.at(-1);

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
 * @param {string} sheetName - The exact name of the sheet tab to load.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [spreadsheet=SpreadsheetApp.getActiveSpreadsheet()] - Optional spreadsheet instance.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} The matched Google Sheet.
 * @throws {Error} If no active spreadsheet exists or the named sheet is not found.
 */
function loadSheet(sheetName, spreadsheet = SpreadsheetApp.getActiveSpreadsheet()) {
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
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} numCols
 * @returns {any[][]}
 */
function readSheetRows(sheet, numCols) {
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return [];
  }

  return sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
}

/**
 * Appends a 2D array of rows to the bottom of a sheet if non-empty.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet | null | undefined} sheet
 * @param {any[][]} rows
 * @param {number} numCols
 * @returns {void}
 */
function appendRows(sheet, rows, numCols) {
  if (!sheet || !Array.isArray(rows) || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, numCols).setValues(rows);
}