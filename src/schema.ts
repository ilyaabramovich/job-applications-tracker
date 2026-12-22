type ColumnIndexMap<T extends readonly string[], Acc extends readonly unknown[] = []> = T extends readonly [
  infer Head extends string,
  ...infer Tail extends readonly string[],
]
  ? { readonly [K in Head]: Acc['length'] } & ColumnIndexMap<Tail, [...Acc, unknown]>
  : { readonly COUNT: Acc['length'] };

/**
 * Builds a frozen 0-based column index map (plus literal `COUNT`) from an ordered column list.
 * Must stay in this file: the top-level calls below run at load time, before other files load.
 */
function defineColumns<const T extends readonly string[]>(
  names: T & ('COUNT' extends T[number] ? "Column name 'COUNT' is reserved." : unknown),
): ColumnIndexMap<T> {
  const columns: Record<string, number> = { COUNT: names.length };
  names.forEach((name, index) => {
    columns[name] = index;
  });
  return Object.freeze(columns) as unknown as ColumnIndexMap<T>;
}

/**
 * A mutable row tuple whose cell types follow `Names` order, looked up by name in `Shape`.
 * Deriving rows from the column list means reordering columns can't desync the types.
 */
type RowOf<Names extends readonly string[], Shape extends Record<Names[number], unknown>> = {
  -readonly [I in keyof Names]: Shape[Names[I] & keyof Shape];
};

/** Ordered column names for the Email Log sheet. */
const EMAIL_LOG_COLUMN_NAMES = [
  'DATE', // Col A
  'COMPANY', // Col B
  'ROLE', // Col C
  'SUBJECT', // Col D
  'STATUS', // Col E
  'SENDER', // Col F
  'LINK', // Col G
  'THREAD_ID', // Col H
] as const;

/**
 * 0-based array column indices (plus `COUNT`) for the Email Log sheet.
 */
const EMAIL_LOG_COLUMNS = defineColumns(EMAIL_LOG_COLUMN_NAMES);

/** Ordered column names for the Applications sheet. */
const APPLICATIONS_COLUMN_NAMES = [
  'FIRST_DATE', // Col A
  'LATEST_DATE', // Col B
  'COMPANY', // Col C
  'ROLE', // Col D
  'HIGHEST_STAGE', // Col E
  'STATUS', // Col F
  'MESSAGE_COUNT', // Col G
  'LATEST_SUBJECT', // Col H
  'LINK', // Col I
  'THREAD_ID', // Col J
] as const;

/**
 * 0-based array column indices (plus `COUNT`) for the Applications sheet.
 */
const APPLICATIONS_COLUMNS = defineColumns(APPLICATIONS_COLUMN_NAMES);

/** Ordered column names for the Status History sheet. */
const STATUS_HISTORY_COLUMN_NAMES = [
  'COMPANY', // Col A
  'ROLE', // Col B
  'FROM_STATUS', // Col C
  'TO_STATUS', // Col D
  'DATE', // Col E
  'SOURCE', // Col F
] as const;

/**
 * 0-based array column indices (plus `COUNT`) for the Status History sheet.
 */
const STATUS_HISTORY_COLUMNS = defineColumns(STATUS_HISTORY_COLUMN_NAMES);

type SheetDate = GoogleAppsScript.Base.Date | Date;
type StatusHistorySource = 'Email Sync' | 'Manual Edit';

type EmailLogShape = {
  DATE: SheetDate | string;
  COMPANY: string;
  ROLE: string;
  SUBJECT: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  STATUS: string;
  SENDER: string;
  LINK: string;
  THREAD_ID: string;
};
type EmailLogRow = RowOf<typeof EMAIL_LOG_COLUMN_NAMES, EmailLogShape>;

type ApplicationShape = {
  FIRST_DATE: SheetDate | string;
  LATEST_DATE: SheetDate | string;
  COMPANY: string;
  ROLE: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  HIGHEST_STAGE: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  STATUS: string;
  MESSAGE_COUNT: number;
  LATEST_SUBJECT: string;
  LINK: string;
  THREAD_ID: string;
};
type ApplicationRow = RowOf<typeof APPLICATIONS_COLUMN_NAMES, ApplicationShape>;

type StatusHistoryShape = {
  COMPANY: string;
  ROLE: string;
  FROM_STATUS: ApplicationStatus;
  TO_STATUS: ApplicationStatus;
  DATE: SheetDate | string;
  SOURCE: StatusHistorySource;
};
type StatusHistoryRow = RowOf<typeof STATUS_HISTORY_COLUMN_NAMES, StatusHistoryShape>;

function toCellString(value: unknown): string {
  return value == null ? '' : String(value);
}

/** Days from the Sheets serial date epoch (1899-12-30) to the Unix epoch. */
const SERIAL_TO_UNIX_DAYS = 25_569;
const WALL_CLOCK_FORMAT = "yyyy-MM-dd'T'HH:mm:ss";
let spreadsheetTimeZone: string | undefined;

/**
 * A date column with number format returns days since 1899-12-30 as wall-clock time in the
 * spreadsheet's time zone, so it is read in that zone, whatever the script's own time zone is.
 */
function toCellDate(value: unknown): SheetDate | string {
  if (typeof value === 'number') {
    spreadsheetTimeZone ??= SpreadsheetApp.getActiveSpreadsheet()?.getSpreadsheetTimeZone() ?? 'Etc/UTC';
    const wallClock = new Date(Math.round((value - SERIAL_TO_UNIX_DAYS) * 86_400) * 1000);
    return Utilities.parseDate(
      Utilities.formatDate(wallClock, 'Etc/UTC', WALL_CLOCK_FORMAT),
      spreadsheetTimeZone,
      WALL_CLOCK_FORMAT,
    );
  }
  return value instanceof Date ? value : toCellString(value);
}

function toCellNumber(value: unknown): number {
  // Only numbers and numeric text: Number() would also turn a Date into epoch ms.
  const n = typeof value === 'string' ? Number(value) : value;
  if (typeof n === 'number' && Number.isFinite(n)) return n;
  console.warn(`expected a number in a cell, got "${String(value)}", using 0`);
  return 0;
}

/**
 * Converts raw cells into a typed row, matching each cell to its converter by column name.
 */
function parseCells<Names extends readonly string[], Shape extends Record<Names[number], unknown>>(
  names: Names,
  cells: unknown[],
  convert: { [K in Names[number]]: (value: unknown) => Shape[K] },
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

function parseStatusHistoryRow(cells: unknown[]): StatusHistoryRow {
  return parseCells<typeof STATUS_HISTORY_COLUMN_NAMES, StatusHistoryShape>(
    STATUS_HISTORY_COLUMN_NAMES,
    cells,
    {
      COMPANY: toCellString,
      ROLE: toCellString,
      FROM_STATUS: parseApplicationStatus,
      TO_STATUS: parseApplicationStatus,
      DATE: toCellDate,
      // Only this script writes the Source column.
      SOURCE: (value) => toCellString(value) as StatusHistorySource,
    },
  );
}

const EMAIL_LOG_TABLE: TableSpec<EmailLogRow> = {
  sheetName: 'Email Log',
  columnNames: EMAIL_LOG_COLUMN_NAMES,
  columnCount: EMAIL_LOG_COLUMNS.COUNT,
  parseRow: parseEmailLogRow,
};

const APPLICATIONS_TABLE: TableSpec<ApplicationRow> = {
  sheetName: 'Applications',
  columnNames: APPLICATIONS_COLUMN_NAMES,
  columnCount: APPLICATIONS_COLUMNS.COUNT,
  parseRow: parseApplicationRow,
};

const STATUS_HISTORY_TABLE: TableSpec<StatusHistoryRow> = {
  sheetName: 'Status History',
  columnNames: STATUS_HISTORY_COLUMN_NAMES,
  columnCount: STATUS_HISTORY_COLUMNS.COUNT,
  parseRow: parseStatusHistoryRow,
};

const ALL_TABLES = [EMAIL_LOG_TABLE, APPLICATIONS_TABLE, STATUS_HISTORY_TABLE];

/**
 * Builds a row tuple from named values, so cells can't be put in the wrong column.
 * Inverse of `parseCells`.
 */
function toRow<Names extends readonly string[], Shape extends Record<Names[number], unknown>>(
  names: Names,
  values: Shape,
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
 * Converts a sheet cell value (Date, timestamp, or date string) to epoch milliseconds.
 */
function toTimestampMs(value: unknown): number {
  // Apps Script V8 dates (GoogleAppsScript.Base.Date) are plain JS Dates at runtime.
  if (value instanceof Date) return value.getTime();
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
  if (typeof value === 'string' && value.trim()) {
    const parsed = Date.parse(value);
    return Number.isNaN(parsed) ? 0 : parsed;
  }
  return 0;
}
