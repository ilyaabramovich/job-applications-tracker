/** 1-based sheet row of the first data row (row 1 is the header). */
const FIRST_DATA_ROW = 2;

/** Inclusive [start, end] zero-based row indices. */
type IndexRange = [number, number];

/** Where a table lives and how to read its rows. Defined per sheet in schema.ts. */
type TableSpec<TRow extends unknown[]> = {
  sheetName: string;
  columnNames: readonly string[];
  columnCount: TRow['length'];
  parseRow: (cells: unknown[]) => TRow;
};

/**
 * One sheet's data rows (header excluded), addressed by zero-based data row index.
 * Every write escapes formula-like text, so email-derived text is always stored as plain text.
 */
type Table<TRow extends unknown[]> = {
  read(): TRow[];
  readRow(rowIndex: number): TRow;
  /** Writes updated rows in place, then appends new rows. */
  write(changes: TableChanges<TRow>): void;
  append(rows: TRow[]): void;
};

/**
 * Opens a table on the active spreadsheet.
 *
 * @throws {Error} If no active spreadsheet exists or the table's sheet is not found.
 */
function openTable<TRow extends unknown[]>(spec: TableSpec<TRow>): Table<TRow> {
  const sheet = getSheet(spec.sheetName);
  const { columnCount, parseRow } = spec;

  const append = (rows: TRow[]): void => {
    if (rows.length === 0) return;
    sheet
      .getRange(sheet.getLastRow() + 1, 1, rows.length, columnCount)
      .setValues(rows.map(escapeFormulaCells));
  };

  return {
    read() {
      const lastRow = sheet.getLastRow();
      if (lastRow < FIRST_DATA_ROW) return [];
      const cells: unknown[][] = sheet
        .getRange(FIRST_DATA_ROW, 1, lastRow - FIRST_DATA_ROW + 1, columnCount)
        .getValues();
      return cells.map(parseRow);
    },

    readRow(rowIndex) {
      const cells = sheet.getRange(rowIndex + FIRST_DATA_ROW, 1, 1, columnCount).getValues()[0];
      if (!cells) throw new Error(`No row at index ${rowIndex} in "${spec.sheetName}"`);
      return parseRow(cells);
    },

    write({ updated, appended }) {
      // Batch contiguous indices into one setValues call each.
      for (const [start, end] of groupContiguousRanges([...updated.keys()])) {
        const rows: TRow[] = [];
        // Every index in a contiguous range is a key of `updated`.
        for (let i = start; i <= end; i++) rows.push(escapeFormulaCells(updated.get(i)!));
        sheet.getRange(start + FIRST_DATA_ROW, 1, rows.length, columnCount).setValues(rows);
      }
      append(appended);
    },

    append,
  };
}

/**
 * Deduplicates, sorts, and merges consecutive integers into inclusive [start, end] ranges.
 */
function groupContiguousRanges(indices: number[]): IndexRange[] {
  const sorted = [...new Set(indices)].sort((a, b) => a - b);
  const ranges: IndexRange[] = [];

  for (const current of sorted) {
    const lastRange = ranges[ranges.length - 1];

    if (lastRange && current === lastRange[1] + 1) {
      lastRange[1] = current;
    } else {
      ranges.push([current, current]);
    }
  }

  return ranges;
}

function getSheet(sheetName: string): GoogleAppsScript.Spreadsheet.Sheet {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('No active spreadsheet found.');
  }

  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Sheet not found: "${sheetName}". Run setup from the Apps Script editor to create it.`);
  }

  return sheet;
}

const FORMULA_PREFIX = /^[=+\-@\t\r]/;

/**
 * Prefixes `'` to string cells Sheets would parse as formulas.
 */
function escapeFormulaCells<TRow extends unknown[]>(row: TRow): TRow {
  return row.map((cell) =>
    typeof cell === 'string' && FORMULA_PREFIX.test(cell) ? `'${cell}` : cell,
  ) as TRow;
}
