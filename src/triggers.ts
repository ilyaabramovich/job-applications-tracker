/**
 * Simple trigger that logs manual status edits in the Applications sheet
 * to the Status History sheet.
 */
function onEdit(event?: GoogleAppsScript.Events.SheetsOnEdit): void {
  if (!event) return;
  const { range, value, oldValue } = event;
  if (!range || range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const sheet = range.getSheet();
  const row = range.getRow();
  if (
    sheet.getName() !== SHEETS.applications ||
    range.getColumn() - 1 !== APPLICATIONS_COLUMNS.STATUS ||
    row < 2
  ) {
    return;
  }

  const fromStatus = String(oldValue || 'Applied');
  const toStatus = typeof value === 'string' ? value : String(value ?? '');
  if (!toStatus || toStatus === fromStatus) return;

  const rowValues = sheet.getRange(row, 1, 1, APPLICATIONS_COLUMNS.KEY + 1).getValues()[0] as unknown[];
  const company = String(rowValues[APPLICATIONS_COLUMNS.COMPANY] ?? '');
  const role = String(rowValues[APPLICATIONS_COLUMNS.ROLE] ?? '');
  const key = String(rowValues[APPLICATIONS_COLUMNS.KEY] || buildApplicationKey(company, role));

  const historyRow: StatusHistoryRow = [
    key,
    company,
    role,
    fromStatus,
    toStatus,
    new Date(),
    'onEdit',
  ];

  const historySheet = loadSheet(SHEETS.statusHistory);
  historySheet.appendRow(historyRow);
}