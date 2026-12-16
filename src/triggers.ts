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

  const toStatus = typeof value === 'string' ? value.trim() : String(value ?? '');
  if (!toStatus) return;
  if (!isApplicationStatus(toStatus)) {
    Logger.log(`WARN: onEdit: "${toStatus}" is not a Status, not recording it`);
    return;
  }

  const cells: unknown[] = sheet.getRange(row, 1, 1, APPLICATIONS_COLUMNS.COUNT).getValues()[0];
  const application = parseApplicationRow(cells);
  const company = application[APPLICATIONS_COLUMNS.COMPANY];
  const role = application[APPLICATIONS_COLUMNS.ROLE];
  const currentHighest = parseApplicationStatus(application[APPLICATIONS_COLUMNS.HIGHEST_STAGE]);

  const { highestStage, transition } = transitionStatus(
    { status: parseApplicationStatus(oldValue), highestStage: currentHighest },
    toStatus,
    'Manual Edit'
  );
  if (!transition) return;

  if (highestStage !== currentHighest) {
    sheet.getRange(row, APPLICATIONS_COLUMNS.HIGHEST_STAGE + 1).setValue(highestStage);
  }

  const historyRow = toStatusHistoryRow({
    COMPANY: company,
    ROLE: role,
    FROM_STATUS: transition.fromStatus,
    TO_STATUS: transition.toStatus,
    DATE: new Date(),
    SOURCE: 'Manual Edit',
  });

  const statusHistorySheet = getSheet(SHEETS.statusHistory);
  statusHistorySheet.appendRow(escapeFormulaCells(historyRow));
  Logger.log(`onEdit: "${company} | ${role}" ${transition.fromStatus} -> ${transition.toStatus}`);
}