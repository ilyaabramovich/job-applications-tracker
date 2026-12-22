/** Header text for a column name: `THREAD_ID` -> `Thread ID`. Only for people: the script reads columns by position. */
function toHeaderText(columnName: string): string {
  return columnName
    .split('_')
    .map((word) => (word === 'ID' ? word : word.charAt(0) + word.slice(1).toLowerCase()))
    .join(' ');
}

/**
 * Creates the Gmail label and any missing tab (with a header row). On a fresh spreadsheet it also
 * deletes the empty default tab, whatever its locale calls it. Existing tabs are never changed.
 */
function createMissingStructure(): void {
  const labelName = getLabelName();
  if (!GmailApp.getUserLabelByName(labelName)) GmailApp.createLabel(labelName);

  const spreadsheet = SpreadsheetApp.getActive();
  const tableNames = ALL_TABLES.map((t) => t.sheetName);
  let inserted = false;
  for (const { sheetName, columnNames } of ALL_TABLES) {
    if (spreadsheet.getSheetByName(sheetName)) continue;
    spreadsheet.insertSheet(sheetName).appendRow(columnNames.map(toHeaderText));
    inserted = true;
  }
  if (!inserted) return;
  for (const sheet of spreadsheet.getSheets()) {
    if (!tableNames.includes(sheet.getName()) && sheet.getLastRow() === 0 && sheet.getLastColumn() === 0) {
      spreadsheet.deleteSheet(sheet);
    }
  }
}

/**
 * One-time setup, run by hand from the Apps Script editor. Creates the Gmail label and any missing
 * tab, replaces every trigger of this project with an hourly Sync run and the installable edit
 * trigger, and puts the Status dropdown on the Applications sheet. Safe to rerun.
 */
function setup(): void {
  createMissingStructure();
  for (const trigger of ScriptApp.getProjectTriggers()) ScriptApp.deleteTrigger(trigger);
  ScriptApp.newTrigger('main').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();

  const sheet = getSheet(APPLICATIONS_TABLE.sheetName);
  try {
    // ponytail: covers the sheet's current rows only; rerun setup if the sheet grows past them.
    sheet
      .getRange(FIRST_DATA_ROW, APPLICATIONS_COLUMNS.STATUS + 1, sheet.getMaxRows() - FIRST_DATA_ROW + 1, 1)
      .setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(STATUS_RANK)).build(),
      );
  } catch (error) {
    // Sheets refuses data validation on a typed column of a table, which has its own dropdown.
    console.warn(
      `setup: Status dropdown not set (${String(error)}). If Applications is a table, set the Status ` +
        `column's type to Dropdown with: ${Object.keys(STATUS_RANK).join(', ')}`,
    );
  }
}

/**
 * Installable edit trigger (created by `setup`) that logs manual status edits in the Applications
 * sheet to the Status History sheet. Not named onEdit: a simple trigger would fire as well and log twice.
 */
function onStatusEdit(event?: GoogleAppsScript.Events.SheetsOnEdit): void {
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
    console.warn(`onStatusEdit: "${toStatus}" is not a Status, not recording it`);
    return;
  }

  // Wait out a running Sync run, so this row's write and the Status History append don't interleave with its writes.
  // 5 min is LockService's longest wait, and fits the installable trigger's 6 min run limit.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5 * 60_000)) {
    console.warn(`onStatusEdit: a sync holds the lock, "${toStatus}" not recorded in Status History`);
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
    console.log(`onStatusEdit: "${company} | ${role}" ${transition.fromStatus} -> ${transition.toStatus}`);
  } finally {
    lock.releaseLock();
  }
}
