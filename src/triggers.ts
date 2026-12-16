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

  const cells: unknown[] = sheet.getRange(row, 1, 1, APPLICATIONS_COLUMNS.TOTAL).getValues()[0];
  const rowValues = parseApplicationRow(cells);
  const company = rowValues[APPLICATIONS_COLUMNS.COMPANY];
  const role = rowValues[APPLICATIONS_COLUMNS.ROLE];
  const key = rowValues[APPLICATIONS_COLUMNS.KEY] || buildApplicationKey(company, role);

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
  Logger.log(`onEdit: "${key}" ${fromStatus} -> ${toStatus}`);
}