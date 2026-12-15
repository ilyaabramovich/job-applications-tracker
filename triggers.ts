/**
 * Simple trigger that logs manual status edits in the Applications sheet
 * to the Status History sheet.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} [e] - The edit event object.
 * @returns {void}
 */
function onEdit(e) {
  const { range, value: toStatus, oldValue } = e || {};
  if (!range || range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const sheet = range.getSheet();
  const row = range.getRow();
  if (
    sheet.getName() !== SHEETS.applications ||
    range.getColumn() !== APP_COLS.STATUS ||
    row < 2
  ) {
    return;
  }

  const fromStatus = oldValue || 'Applied';
  if (!toStatus || toStatus === fromStatus) return;

  const rowValues = sheet.getRange(row, 1, 1, APP_COLS.APP_KEY).getValues()[0];
  const company = rowValues[colIdx(APP_COLS.COMPANY)] || '';
  const role = rowValues[colIdx(APP_COLS.ROLE)] || '';
  const appKey = rowValues[colIdx(APP_COLS.APP_KEY)] || buildAppKey(company, role);

  const historySheet = loadSheet(SHEETS.statusHistory);
  historySheet.appendRow([
    appKey,
    company,
    role,
    fromStatus,
    toStatus,
    new Date(),
    'onEdit',
  ]);
}