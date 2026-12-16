/**
 * Simple trigger that logs manual status edits in the Applications sheet
 * to the Status History sheet.
 */
function onEdit(event?: GoogleAppsScript.Events.SheetsOnEdit): void {
  if (!event) return;
  const { range, value, oldValue } = event;
  if (!range || range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const rowIndex = range.getRow() - FIRST_DATA_ROW;
  if (
    range.getSheet().getName() !== APPLICATIONS_TABLE.sheetName ||
    range.getColumn() - 1 !== APPLICATIONS_COLUMNS.STATUS ||
    rowIndex < 0
  ) {
    return;
  }

  const toStatus = typeof value === 'string' ? value.trim() : String(value ?? '');
  if (!toStatus) return;
  if (!isApplicationStatus(toStatus)) {
    Logger.log(`WARN: onEdit: "${toStatus}" is not a Status, not recording it`);
    return;
  }

  // Wait out a running Sync run, so this row's write and the Status History append don't interleave with its writes.
  // ponytail: simple triggers stop at 30s, so an edit during a longer Sync run is not recorded;
  // switch onEdit to an installable trigger (6 min limit) if that bites.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25_000)) {
    Logger.log(`WARN: onEdit: a sync holds the lock, "${toStatus}" not recorded in Status History`);
    return;
  }

  try {
    const applicationsTable = openTable(APPLICATIONS_TABLE);
    const application = applicationsTable.readRow(rowIndex);
    const company = application[APPLICATIONS_COLUMNS.COMPANY];
    const role = application[APPLICATIONS_COLUMNS.ROLE];
    const currentHighest = parseApplicationStatus(application[APPLICATIONS_COLUMNS.HIGHEST_STAGE]);

    const { highestStage, transition } = transitionStatus(
      { status: parseApplicationStatus(oldValue), highestStage: currentHighest },
      toStatus,
      'Manual Edit',
    );
    if (!transition) return;

    if (highestStage !== currentHighest) {
      application[APPLICATIONS_COLUMNS.HIGHEST_STAGE] = highestStage;
      applicationsTable.write({ updated: new Map([[rowIndex, application]]), appended: [] });
    }

    const historyRow = toStatusHistoryRow({
      COMPANY: company,
      ROLE: role,
      FROM_STATUS: transition.fromStatus,
      TO_STATUS: transition.toStatus,
      DATE: new Date(),
      SOURCE: 'Manual Edit',
    });

    openTable(STATUS_HISTORY_TABLE).append([historyRow]);
    Logger.log(`onEdit: "${company} | ${role}" ${transition.fromStatus} -> ${transition.toStatus}`);
  } finally {
    lock.releaseLock();
  }
}
