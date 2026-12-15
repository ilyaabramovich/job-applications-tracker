/**
 * @typedef {Object} SyncState
 * @property {any[][]} logData - Existing rows from the Email Log sheet.
 * @property {any[][]} appsData - Existing rows from the Applications sheet.
 * @property {Map<string, TrackedRowEntry>} logByThreadId - Lookup of log rows by Gmail thread ID.
 * @property {Map<string, TrackedRowEntry>} appByKey - Lookup of application rows by normalized company+role key.
 * @property {Map<string, TrackedRowEntry>} appByThreadId - Lookup of application rows by Gmail thread ID.
 * @property {any[][]} newLogRows - New rows queued to append to Email Log.
 * @property {any[][]} newAppRows - New rows queued to append to Applications.
 * @property {any[][]} newHistoryRows - New status transition rows queued to append to Status History.
 */

/**
 * Synchronizes labeled Gmail job-application threads into the Email Log,
 * Applications, and Status History Google Sheets using batched reads and writes.
 *
 * @returns {void}
 */
function syncJobApplications() {
  const logSheet = loadSheet(SHEETS.emailLog);
  const appsSheet = loadSheet(SHEETS.applications);
  const historySheet = loadSheet(SHEETS.statusHistory);

  const props = PropertiesService.getScriptProperties();
  const lastSyncMs = Number(props.getProperty('LAST_SYNC_MS') || 0);
  const searchQuery = lastSyncMs > 0 ? `label:${LABEL_NAME} newer_than:7d` : `label:${LABEL_NAME}`;

  const threads = GmailApp.search(searchQuery, 0, THREADS_COUNT);
  if (!threads.length) return;

  const state = loadSyncState(logSheet, appsSheet);
  let maxSeenDateMs = lastSyncMs;

  for (const thread of threads) {
    const lastMsgMs = thread.getLastMessageDate()?.getTime() ?? 0;
    if (lastMsgMs > maxSeenDateMs) maxSeenDateMs = lastMsgMs;

    const threadId = thread.getId();
    const existingLog = state.logByThreadId.get(threadId);

    if (existingLog && lastSyncMs > 0 && lastMsgMs <= lastSyncMs) {
      continue;
    }

    processThread(thread, existingLog, state);
  }

  persistSyncState(logSheet, appsSheet, historySheet, state);

  if (maxSeenDateMs > lastSyncMs) {
    props.setProperty('LAST_SYNC_MS', String(maxSeenDateMs));
  }
}

/**
 * Loads existing Email Log and Applications rows into indexed in-memory maps.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} logSheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} appsSheet
 * @returns {SyncState}
 */
function loadSyncState(logSheet, appsSheet) {
  const logData = readSheetRows(logSheet, LOG_COLS.TOTAL);
  const logByThreadId = new Map();

  logData.forEach((row, rowIndex) => {
    const threadId = String(row[colIdx(LOG_COLS.THREAD_ID)] || '');
    if (threadId) {
      logByThreadId.set(threadId, { rowIndex, row, dirty: false });
    }
  });

  const appsData = readSheetRows(appsSheet, APP_COLS.TOTAL);
  const appByKey = new Map();
  const appByThreadId = new Map();

  appsData.forEach((row, rowIndex) => {
    const company = String(row[colIdx(APP_COLS.COMPANY)] || '');
    const role = String(row[colIdx(APP_COLS.ROLE)] || '');
    const key = String(row[colIdx(APP_COLS.APP_KEY)] || buildAppKey(company, role)).toLowerCase();
    const threadId = String(row[colIdx(APP_COLS.THREAD_ID)] || '');
    const entry = { rowIndex, row, dirty: false };

    if (key) appByKey.set(key, entry);
    if (threadId) appByThreadId.set(threadId, entry);
  });

  return {
    logData,
    appsData,
    logByThreadId,
    appByKey,
    appByThreadId,
    newLogRows: [],
    newAppRows: [],
    newHistoryRows: [],
  };
}

/**
 * Extracts metadata from a Gmail thread and updates in-memory log, application,
 * and status-history collections.
 *
 * @param {GoogleAppsScript.Gmail.GmailThread} thread
 * @param {TrackedRowEntry | undefined} existingLog
 * @param {SyncState} state
 * @returns {void}
 */
function processThread(thread, existingLog, state) {
  const threadId = thread.getId();
  const messages = thread.getMessages();
  const firstMsg = messages[0];
  const latestMsg = messages.at(-1);

  const subject = (firstMsg.getSubject() || '').trim();
  const latestSubject = (latestMsg.getSubject() || subject).trim();
  const sender = (firstMsg.getFrom() || '').trim();
  const firstDate = firstMsg.getDate();
  const latestDate = latestMsg.getDate();
  const combinedText = `${latestMsg.getSubject() || ''} ${latestMsg.getPlainBody() || ''}`.trim();
  const status = detectStatus(combinedText);

  if (!existingLog) {
    const emailLink = thread.getPermalink();
    const company = extractCompany(sender, subject);
    const role = extractRole(subject, combinedText);
    const appKey = buildAppKey(company, role);

    const logRow = [
      latestDate,
      company,
      role,
      latestSubject,
      status,
      sender,
      emailLink,
      threadId,
      appKey,
    ];
    state.newLogRows.push(logRow);
    state.logByThreadId.set(threadId, { rowIndex: -1, row: logRow, dirty: false });

    upsertApplication(state, {
      appKey,
      company,
      role,
      status,
      firstDate,
      latestDate,
      latestSubject,
      emailLink,
      threadId,
      messageCount: messages.length,
    });
    return;
  }

  if (status === 'Applied') return;

  if (existingLog.row[colIdx(LOG_COLS.STATUS)] !== status) {
    existingLog.row[colIdx(LOG_COLS.STATUS)] = status;
    existingLog.dirty = true;
  }

  const existingApp = state.appByThreadId.get(threadId);
  if (existingApp && existingApp.row[colIdx(APP_COLS.STATUS)] !== status) {
    const r = existingApp.row;
    const oldStatus = r[colIdx(APP_COLS.STATUS)] || 'Applied';
    const company = r[colIdx(APP_COLS.COMPANY)] || '';
    const role = r[colIdx(APP_COLS.ROLE)] || '';
    const appKey = r[colIdx(APP_COLS.APP_KEY)] || buildAppKey(company, role);

    r[colIdx(APP_COLS.LATEST_DATE)] = latestDate;
    r[colIdx(APP_COLS.HIGHEST_STAGE)] = pickHigherStage(r[colIdx(APP_COLS.HIGHEST_STAGE)] || 'Applied', status);
    r[colIdx(APP_COLS.STATUS)] = status;
    r[colIdx(APP_COLS.LATEST_SUBJECT)] = latestSubject;
    existingApp.dirty = true;

    state.newHistoryRows.push([appKey, company, role, oldStatus, status, latestDate, 'Email Sync']);
  }
}

/**
 * Updates an existing application entry in memory or queues a new application row.
 *
 * @param {SyncState} state
 * @param {Object} details
 * @param {string} details.appKey
 * @param {string} details.company
 * @param {string} details.role
 * @param {ApplicationStatus} details.status
 * @param {GoogleAppsScript.Base.Date} details.firstDate
 * @param {GoogleAppsScript.Base.Date} details.latestDate
 * @param {string} details.latestSubject
 * @param {string} details.emailLink
 * @param {string} details.threadId
 * @param {number} details.messageCount
 * @returns {void}
 */
function upsertApplication(state, details) {
  const {
    appKey,
    company,
    role,
    status,
    firstDate,
    latestDate,
    latestSubject,
    emailLink,
    threadId,
    messageCount,
  } = details;

  const normalizedKey = appKey.toLowerCase();
  const existingApp = state.appByKey.get(normalizedKey) || state.appByThreadId.get(threadId);

  if (existingApp) {
    const r = existingApp.row;
    const oldStatus = r[colIdx(APP_COLS.STATUS)] || 'Applied';

    r[colIdx(APP_COLS.LATEST_DATE)] = latestDate;
    r[colIdx(APP_COLS.HIGHEST_STAGE)] = pickHigherStage(r[colIdx(APP_COLS.HIGHEST_STAGE)] || 'Applied', status);
    if (status !== 'Applied' || oldStatus === 'Applied') {
      r[colIdx(APP_COLS.STATUS)] = status;
    }
    r[colIdx(APP_COLS.MSG_COUNT)] = Number(r[colIdx(APP_COLS.MSG_COUNT)] || 0) + messageCount;
    r[colIdx(APP_COLS.LATEST_SUBJECT)] = latestSubject;
    r[colIdx(APP_COLS.LINK)] = emailLink;
    r[colIdx(APP_COLS.THREAD_ID)] = threadId;
    existingApp.dirty = true;
    state.appByThreadId.set(threadId, existingApp);

    if (status !== 'Applied' && oldStatus !== status) {
      state.newHistoryRows.push([appKey, company, role, oldStatus, status, latestDate, 'Email Sync']);
    }
    return;
  }

  const appRow = [
    firstDate,
    latestDate,
    company,
    role,
    pickHigherStage('Applied', status),
    status,
    messageCount,
    latestSubject,
    emailLink,
    threadId,
    appKey,
  ];
  state.newAppRows.push(appRow);

  const newEntry = { rowIndex: -1, row: appRow, dirty: false };
  state.appByKey.set(normalizedKey, newEntry);
  state.appByThreadId.set(threadId, newEntry);

  if (status !== 'Applied') {
    state.newHistoryRows.push([appKey, company, role, 'Applied', status, latestDate, 'Email Sync']);
  }
}

/**
 * Flushes modified rows and appends new rows across all target sheets.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} logSheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} appsSheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} historySheet
 * @param {SyncState} state
 * @returns {void}
 */
function persistSyncState(logSheet, appsSheet, historySheet, state) {
  flushDirtyRows(logSheet, state.logData, state.logByThreadId.values(), LOG_COLS.TOTAL);
  flushDirtyRows(appsSheet, state.appsData, state.appByKey.values(), APP_COLS.TOTAL);

  appendRows(logSheet, state.newLogRows, LOG_COLS.TOTAL);
  appendRows(appsSheet, state.newAppRows, APP_COLS.TOTAL);
  appendRows(historySheet, state.newHistoryRows, HISTORY_COLS.TOTAL);
}