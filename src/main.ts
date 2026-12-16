function main(): void {
  syncApplications();
}

/**
 * Full resync: clears every data row (header kept) on all three tabs, forgets the Last sync time,
 * then re-reads every labelled thread. Manual edits (Status, company/role fixes) are lost.
 * Run by hand from the Apps Script editor. Holds the script lock throughout, so a scheduled
 * Sync run can't write into the cleared sheets.
 */
function fullResync(): void {
  const ran = withScriptLock('fullResync', () => {
    for (const sheetName of [EMAIL_LOG_TABLE, APPLICATIONS_TABLE, STATUS_HISTORY_TABLE].map(
      (t) => t.sheetName,
    )) {
      const sheet = getSheet(sheetName);
      const lastRow = sheet.getLastRow();
      if (lastRow >= FIRST_DATA_ROW) {
        // clearContent keeps formatting and the Status dropdown.
        sheet.getRange(FIRST_DATA_ROW, 1, lastRow - FIRST_DATA_ROW + 1, sheet.getMaxColumns()).clearContent();
      }
    }
    PropertiesService.getScriptProperties().deleteProperty(LAST_SYNC_PROPERTY);
    syncApplicationsLocked();
  });
  if (!ran)
    throw new Error('fullResync: a sync is running, nothing was cleared. Try again in a few minutes.');
}
