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
    row < FIRST_DATA_ROW
  ) {
    return;
  }

  const fromStatus = String(oldValue || 'Applied');
  const toStatus = typeof value === 'string' ? value : String(value ?? '');
  if (!toStatus || toStatus === fromStatus) return;

  const cells: unknown[] = sheet.getRange(row, 1, 1, APPLICATIONS_COLUMNS.COUNT).getValues()[0];
  const application = parseApplicationRow(cells);
  const company = application[APPLICATIONS_COLUMNS.COMPANY];
  const role = application[APPLICATIONS_COLUMNS.ROLE];

  const historyRow = toStatusHistoryRow({
    COMPANY: company,
    ROLE: role,
    FROM_STATUS: fromStatus,
    TO_STATUS: toStatus,
    DATE: new Date(),
    SOURCE: 'Manual Edit',
  });

  const statusHistorySheet = getSheet(SHEETS.statusHistory);
  statusHistorySheet.appendRow(escapeFormulaCells(historyRow));
  Logger.log(`onEdit: "${company} | ${role}" ${fromStatus} -> ${toStatus}`);
}