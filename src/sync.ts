type SyncState = {
  /** Existing rows from the Email Log sheet. */
  logData: EmailLogRow[];
  /** Existing rows from the Applications sheet. */
  applicationsData: ApplicationRow[];
  /** Lookup of log rows by Gmail thread ID. */
  logByThreadId: Map<string, TrackedRowEntry<EmailLogRow>>;
  /** Lookup of application rows by normalized company+role key. */
  applicationByKey: Map<string, TrackedRowEntry<ApplicationRow>>;
  /** Lookup of application rows by Gmail thread ID. */
  applicationByThreadId: Map<string, TrackedRowEntry<ApplicationRow>>;
  /** New rows queued to append to Email Log. */
  newLogRows: EmailLogRow[];
  /** New rows queued to append to Applications. */
  newApplicationsRows: ApplicationRow[];
  /** New status transition rows queued to append to Status History. */
  newStatusHistoryRows: StatusHistoryRow[];
  /** Zero-based row indices in logData modified during sync. */
  dirtyLogRows: Set<number>;
  /** Zero-based row indices in applicationsData modified during sync. */
  dirtyApplicationRows: Set<number>;
};

type ApplicationDetails = {
  key: string;
  company: string;
  role: string;
  status: ApplicationStatus;
  firstDate: SheetDate;
  latestDate: SheetDate;
  latestSubject: string;
  emailLink: string;
  threadId: string;
  messageCount: number;
};

const SEARCH_OVERLAP_SECONDS = 300;

/**
 * Synchronizes labeled Gmail job-application threads into the Email Log,
 * Applications, and Status History Google Sheets using batched reads and writes.
 */
function syncJobApplications(): void {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10_000)) {
    Logger.log('WARN: syncJobApplications: another sync holds the lock, skipping run');
    return;
  }

  try {
    const logSheet = loadSheet(SHEETS.emailLog);
    const applicationsSheet = loadSheet(SHEETS.applications);
    const historySheet = loadSheet(SHEETS.statusHistory);

    const props = PropertiesService.getScriptProperties();
    const lastSyncMs = Number(props.getProperty('LAST_SYNC_MS') || 0);
    const searchQuery = buildSearchQuery(lastSyncMs);

    const threads = fetchThreads(searchQuery);
    Logger.log(`syncJobApplications: query "${searchQuery}" returned ${threads.length} thread(s)`);
    if (!threads.length) return;

    // Process oldest-to-newest so FIRST_DATE, LATEST_DATE, and Status History stay chronological.
    threads.reverse();

    const state = loadSyncState(logSheet, applicationsSheet);
    let maxSeenDateMs = lastSyncMs;
    let skipped = 0;

    for (const thread of threads) {
      const lastMsgMs = thread.getLastMessageDate()?.getTime() ?? 0;
      if (lastMsgMs > maxSeenDateMs) maxSeenDateMs = lastMsgMs;

      const threadId = thread.getId();
      const existingLog = state.logByThreadId.get(threadId);

      if (existingLog && lastSyncMs > 0 && lastMsgMs <= lastSyncMs) {
        skipped++;
        continue;
      }

      processThread(thread, existingLog, state, lastSyncMs);
    }

    Logger.log(
      `syncJobApplications: processed ${threads.length - skipped}, skipped ${skipped} unchanged; ` +
        `log +${state.newLogRows.length}/~${state.dirtyLogRows.size}, ` +
        `applications +${state.newApplicationsRows.length}/~${state.dirtyApplicationRows.size}, ` +
        `status history +${state.newStatusHistoryRows.length}`
    );
    persistSyncState(logSheet, applicationsSheet, historySheet, state);

    if (maxSeenDateMs > lastSyncMs) {
      props.setProperty('LAST_SYNC_MS', String(maxSeenDateMs));
      Logger.log(`syncJobApplications: LAST_SYNC_MS -> ${new Date(maxSeenDateMs).toISOString()}`);
    }
  } catch (err) {
    Logger.log('ERROR: syncJobApplications failed: %s', err instanceof Error ? err.stack : err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Builds the Gmail search query, using an overlap window derived from `lastSyncMs`.
 */
function buildSearchQuery(lastSyncMs: number): string {
  if (lastSyncMs <= 0) return `label:${LABEL_NAME}`;
  const afterSeconds = Math.max(0, Math.floor(lastSyncMs / 1000) - SEARCH_OVERLAP_SECONDS);
  return `label:${LABEL_NAME} after:${afterSeconds}`;
}

/**
 * Fetches all matching Gmail threads in batches of `THREADS_COUNT`.
 */
function fetchThreads(searchQuery: string): GoogleAppsScript.Gmail.GmailThread[] {
  const threads: GoogleAppsScript.Gmail.GmailThread[] = [];
  let start = 0;

  while (true) {
    const batch = GmailApp.search(searchQuery, start, THREADS_COUNT);
    threads.push(...batch);
    if (batch.length < THREADS_COUNT) break;
    start += batch.length;
  }

  return threads;
}

/**
 * Loads existing Email Log and Applications rows into indexed in-memory maps.
 */
function loadSyncState(
  logSheet: GoogleAppsScript.Spreadsheet.Sheet,
  applicationsSheet: GoogleAppsScript.Spreadsheet.Sheet
): SyncState {
  const logData = readSheetRows(logSheet, EMAIL_LOG_COLUMNS.TOTAL, parseEmailLogRow);
  const logByThreadId = new Map<string, TrackedRowEntry<EmailLogRow>>();

  logData.forEach((row, rowIndex) => {
    const threadId = row[EMAIL_LOG_COLUMNS.THREAD_ID];
    if (threadId) {
      logByThreadId.set(threadId, { rowIndex, row });
    }
  });

  const applicationsData = readSheetRows(applicationsSheet, APPLICATIONS_COLUMNS.TOTAL, parseApplicationRow);
  const applicationByKey = new Map<string, TrackedRowEntry<ApplicationRow>>();
  const applicationByThreadId = new Map<string, TrackedRowEntry<ApplicationRow>>();

  applicationsData.forEach((row, rowIndex) => {
    const company = row[APPLICATIONS_COLUMNS.COMPANY];
    const role = row[APPLICATIONS_COLUMNS.ROLE];
    const key = (row[APPLICATIONS_COLUMNS.KEY] || buildApplicationKey(company, role)).toLowerCase();
    const threadId = row[APPLICATIONS_COLUMNS.THREAD_ID];
    const entry: TrackedRowEntry<ApplicationRow> = { rowIndex, row };

    if (key) applicationByKey.set(key, entry);
    if (threadId) applicationByThreadId.set(threadId, entry);
  });

  return {
    logData,
    applicationsData,
    logByThreadId,
    applicationByKey,
    applicationByThreadId,
    newLogRows: [],
    newApplicationsRows: [],
    newStatusHistoryRows: [],
    dirtyLogRows: new Set<number>(),
    dirtyApplicationRows: new Set<number>(),
  };
}

/**
 * Scans messages in a thread from newest to oldest and returns the latest
 * non-'Applied' status, defaulting to 'Applied'.
 */
function detectThreadStatus(messages: GoogleAppsScript.Gmail.GmailMessage[]): ApplicationStatus {
  for (let i = messages.length - 1; i >= 0; i--) {
    const msg = messages[i];
    const text = `${msg.getSubject() || ''} ${msg.getPlainBody() || ''}`.trim();
    const status = detectStatus(text);
    if (status !== 'Applied') return status;
  }

  return 'Applied';
}

/**
 * Converts a sheet cell value (Date, timestamp, or date string) to epoch milliseconds.
 */
function toTimestampMs(value: unknown): number {
  if (value instanceof Date) return value.getTime();
  if (typeof value === 'object' && value !== null && 'getTime' in value && typeof value.getTime === 'function') {
    return Number(value.getTime());
  }
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
  if (typeof value === 'string' && value.trim()) {
    const parsed = Date.parse(value);
    return Number.isNaN(parsed) ? 0 : parsed;
  }
  return 0;
}

/**
 * Extracts metadata from a Gmail thread and updates in-memory log, application,
 * and status-history collections.
 */
function processThread(
  thread: GoogleAppsScript.Gmail.GmailThread,
  existingLog: TrackedRowEntry<EmailLogRow> | undefined,
  state: SyncState,
  lastSyncMs: number
): void {
  const threadId = thread.getId();
  const messages = thread.getMessages();
  if (!messages.length) {
    Logger.log(`WARN: processThread: thread ${threadId} has no messages, skipping`);
    return;
  }

  const firstMsg = messages[0];
  const latestMsg = messages[messages.length - 1];

  const subject = (firstMsg.getSubject() || '').trim();
  const latestSubject = (latestMsg.getSubject() || subject).trim();
  const sender = (firstMsg.getFrom() || '').trim();
  const firstDate = firstMsg.getDate();
  const latestDate = latestMsg.getDate();
  const emailLink = thread.getPermalink();
  const status = detectThreadStatus(messages);

  if (!existingLog) {
    const company = extractCompany(sender, subject);
    const bodyForRole =
      firstMsg === latestMsg
        ? firstMsg.getPlainBody()
        : `${firstMsg.getPlainBody() || ''} ${latestMsg.getPlainBody() || ''}`;
    const role = extractRole(subject, bodyForRole);
    const key = buildApplicationKey(company, role);

    const logRow: EmailLogRow = [
      latestDate,
      company,
      role,
      latestSubject,
      status,
      sender,
      emailLink,
      threadId,
      key,
    ];
    state.newLogRows.push(logRow);
    state.logByThreadId.set(threadId, { rowIndex: null, row: logRow });

    upsertApplication(state, {
      key,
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

  const logRow = existingLog.row;
  const oldLogStatus = parseApplicationStatus(logRow[EMAIL_LOG_COLUMNS.STATUS]);
  let logChanged = false;

  if (latestDate.getTime() > toTimestampMs(logRow[EMAIL_LOG_COLUMNS.DATE])) {
    logRow[EMAIL_LOG_COLUMNS.DATE] = latestDate;
    logRow[EMAIL_LOG_COLUMNS.SUBJECT] = latestSubject;
    logChanged = true;
  }
  if (status !== oldLogStatus && (status !== 'Applied' || oldLogStatus === 'Applied')) {
    logRow[EMAIL_LOG_COLUMNS.STATUS] = status;
    logChanged = true;
  }
  if (logChanged && existingLog.rowIndex !== null) {
    state.dirtyLogRows.add(existingLog.rowIndex);
  }

  const existingApplication = state.applicationByThreadId.get(threadId);
  if (!existingApplication) return;

  const newMessageDelta =
    lastSyncMs > 0
      ? messages.filter((msg) => (msg.getDate()?.getTime() ?? 0) > lastSyncMs).length
      : 0;

  applyApplicationUpdate(state, existingApplication, {
    key: logRow[EMAIL_LOG_COLUMNS.KEY],
    company: logRow[EMAIL_LOG_COLUMNS.COMPANY],
    role: logRow[EMAIL_LOG_COLUMNS.ROLE],
    status,
    firstDate,
    latestDate,
    latestSubject,
    emailLink,
    threadId,
    messageDelta: newMessageDelta,
  });
}

/**
 * Applies an incoming thread update to an existing application row in memory
 * and records any status transition in Status History.
 */
function applyApplicationUpdate(
  state: SyncState,
  entry: TrackedRowEntry<ApplicationRow>,
  details: Omit<ApplicationDetails, 'messageCount'> & { messageDelta: number }
): void {
  const r = entry.row;
  const oldStatus = parseApplicationStatus(r[APPLICATIONS_COLUMNS.STATUS]);
  const currentHighest = parseApplicationStatus(r[APPLICATIONS_COLUMNS.HIGHEST_STAGE]);
  const { status, firstDate, latestDate, latestSubject, emailLink, threadId, messageDelta } = details;

  const existingFirstMs = toTimestampMs(r[APPLICATIONS_COLUMNS.FIRST_DATE]);
  if (!existingFirstMs || firstDate.getTime() < existingFirstMs) {
    r[APPLICATIONS_COLUMNS.FIRST_DATE] = firstDate;
  }

  if (latestDate.getTime() >= toTimestampMs(r[APPLICATIONS_COLUMNS.LATEST_DATE])) {
    r[APPLICATIONS_COLUMNS.LATEST_DATE] = latestDate;
    r[APPLICATIONS_COLUMNS.LATEST_SUBJECT] = latestSubject;
    r[APPLICATIONS_COLUMNS.LINK] = emailLink;
    r[APPLICATIONS_COLUMNS.THREAD_ID] = threadId;
  }

  r[APPLICATIONS_COLUMNS.HIGHEST_STAGE] = pickHigherStage(currentHighest, status);

  if (status !== 'Applied' || oldStatus === 'Applied') {
    r[APPLICATIONS_COLUMNS.STATUS] = status;
  }

  if (messageDelta > 0) {
    r[APPLICATIONS_COLUMNS.MSG_COUNT] = r[APPLICATIONS_COLUMNS.MSG_COUNT] + messageDelta;
  }

  if (entry.rowIndex !== null) {
    state.dirtyApplicationRows.add(entry.rowIndex);
  }
  state.applicationByThreadId.set(threadId, entry);

  const effectiveCompany = details.company || r[APPLICATIONS_COLUMNS.COMPANY];
  const effectiveRole = details.role || r[APPLICATIONS_COLUMNS.ROLE];
  const effectiveKey =
    details.key || r[APPLICATIONS_COLUMNS.KEY] || buildApplicationKey(effectiveCompany, effectiveRole);

  if (status !== 'Applied' && oldStatus !== status) {
    state.newStatusHistoryRows.push([
      effectiveKey,
      effectiveCompany,
      effectiveRole,
      oldStatus,
      status,
      latestDate,
      'Email Sync',
    ]);
  }
}

/**
 * Updates an existing application entry in memory or queues a new application row.
 */
function upsertApplication(state: SyncState, details: ApplicationDetails): void {
  const {
    key,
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

  const normalizedKey = key.toLowerCase();
  const existingApplication =
    (normalizedKey ? state.applicationByKey.get(normalizedKey) : undefined) ||
    state.applicationByThreadId.get(threadId);

  if (existingApplication) {
    applyApplicationUpdate(state, existingApplication, {
      key,
      company,
      role,
      status,
      firstDate,
      latestDate,
      latestSubject,
      emailLink,
      threadId,
      messageDelta: messageCount,
    });
    return;
  }

  const applicationRow: ApplicationRow = [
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
    key,
  ];
  state.newApplicationsRows.push(applicationRow);

  const newEntry: TrackedRowEntry<ApplicationRow> = { rowIndex: null, row: applicationRow };
  if (normalizedKey) state.applicationByKey.set(normalizedKey, newEntry);
  state.applicationByThreadId.set(threadId, newEntry);

  if (status !== 'Applied') {
    state.newStatusHistoryRows.push([key, company, role, 'Applied', status, latestDate, 'Email Sync']);
  }
}

/**
 * Flushes modified rows and appends new rows across all target sheets.
 */
function persistSyncState(
  logSheet: GoogleAppsScript.Spreadsheet.Sheet,
  applicationsSheet: GoogleAppsScript.Spreadsheet.Sheet,
  historySheet: GoogleAppsScript.Spreadsheet.Sheet,
  state: SyncState
): void {
  flushDirtyRows(logSheet, state.logData, state.dirtyLogRows, EMAIL_LOG_COLUMNS.TOTAL);
  flushDirtyRows(applicationsSheet, state.applicationsData, state.dirtyApplicationRows, APPLICATIONS_COLUMNS.TOTAL);

  appendRows(logSheet, state.newLogRows, EMAIL_LOG_COLUMNS.TOTAL);
  appendRows(applicationsSheet, state.newApplicationsRows, APPLICATIONS_COLUMNS.TOTAL);
  appendRows(historySheet, state.newStatusHistoryRows, STATUS_HISTORY_COLUMNS.TOTAL);
}