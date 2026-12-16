/**
 * Plain-data view of one Gmail Thread, produced by the Gmail adapter (`toThreadSnapshot`).
 */
type ThreadSnapshot = {
  threadId: string;
  company: string;
  role: string;
  status: ApplicationStatus;
  firstDate: SheetDate;
  latestDate: SheetDate;
  latestSubject: string;
  sender: string;
  link: string;
  messageDates: SheetDate[];
};

type TableChanges<TRow> = {
  /** Changed existing rows, keyed by zero-based data row index (header excluded). */
  updated: Map<number, TRow>;
  /** New rows to append, in order. */
  appended: TRow[];
};

type MergeResult = {
  emailLog: TableChanges<EmailLogRow>;
  applications: TableChanges<ApplicationRow>;
  statusHistory: StatusHistoryRow[];
};

type ExistingRows = {
  emailLog: EmailLogRow[];
  applications: ApplicationRow[];
};

/** A row copy plus where it lives: its data row index, or `null` if it is queued for append. */
type TrackedRow<TRow> = { rowIndex: number | null; row: TRow };

type MergeLedger = MergeResult & {
  logByThreadId: Map<string, TrackedRow<EmailLogRow>>;
  applicationByKey: Map<string, TrackedRow<ApplicationRow>>;
  applicationByThreadId: Map<string, TrackedRow<ApplicationRow>>;
};

type ApplicationUpdate = ThreadSnapshot & { messageDelta: number };

/**
 * Application merge: folds Thread snapshots (oldest first) into the existing Email Log and
 * Applications rows. Pure: inputs are not mutated; returns the row changes to write.
 */
function mergeThreads(existing: ExistingRows, snapshots: ThreadSnapshot[], lastSyncMs: number): MergeResult {
  const ledger = createLedger(existing);
  for (const snapshot of snapshots) {
    const logEntry = ledger.logByThreadId.get(snapshot.threadId);
    if (logEntry) {
      mergeKnownThread(ledger, logEntry, snapshot, lastSyncMs);
    } else {
      mergeNewThread(ledger, snapshot);
    }
  }
  return { emailLog: ledger.emailLog, applications: ledger.applications, statusHistory: ledger.statusHistory };
}

function createLedger(existing: ExistingRows): MergeLedger {
  const ledger: MergeLedger = {
    emailLog: { updated: new Map(), appended: [] },
    applications: { updated: new Map(), appended: [] },
    statusHistory: [],
    logByThreadId: new Map(),
    applicationByKey: new Map(),
    applicationByThreadId: new Map(),
  };

  existing.emailLog.forEach((source, rowIndex) => {
    const threadId = source[EMAIL_LOG_COLUMNS.THREAD_ID];
    if (threadId) ledger.logByThreadId.set(threadId, { rowIndex, row: [...source] as EmailLogRow });
  });

  existing.applications.forEach((source, rowIndex) => {
    const entry: TrackedRow<ApplicationRow> = { rowIndex, row: [...source] as ApplicationRow };
    const key = buildApplicationKey(entry.row[APPLICATIONS_COLUMNS.COMPANY], entry.row[APPLICATIONS_COLUMNS.ROLE]);
    const threadId = entry.row[APPLICATIONS_COLUMNS.THREAD_ID];
    if (key) ledger.applicationByKey.set(key, entry);
    if (threadId) ledger.applicationByThreadId.set(threadId, entry);
  });

  return ledger;
}

/**
 * Finds the Application for a Thread: by Application key first, then by the Application's latest thread ID.
 */
function findApplication(
  ledger: MergeLedger,
  company: string,
  role: string,
  threadId: string
): TrackedRow<ApplicationRow> | undefined {
  const key = buildApplicationKey(company, role);
  return (key ? ledger.applicationByKey.get(key) : undefined) ?? ledger.applicationByThreadId.get(threadId);
}

function markChanged<TRow>(table: TableChanges<TRow>, entry: TrackedRow<TRow>): void {
  if (entry.rowIndex !== null) table.updated.set(entry.rowIndex, entry.row);
}

/** A detected 'Applied' never overwrites a later Status. */
function canReplaceStatus(current: ApplicationStatus, incoming: ApplicationStatus): boolean {
  return incoming !== 'Applied' || current === 'Applied';
}

function mergeNewThread(ledger: MergeLedger, s: ThreadSnapshot): void {
  const logRow: EmailLogRow = [s.latestDate, s.company, s.role, s.latestSubject, s.status, s.sender, s.link, s.threadId];
  ledger.emailLog.appended.push(logRow);
  ledger.logByThreadId.set(s.threadId, { rowIndex: null, row: logRow });

  const existing = findApplication(ledger, s.company, s.role, s.threadId);
  if (existing) {
    applyApplicationUpdate(ledger, existing, { ...s, messageDelta: s.messageDates.length });
    return;
  }

  const applicationRow: ApplicationRow = [
    s.firstDate,
    s.latestDate,
    s.company,
    s.role,
    pickHigherStage('Applied', s.status),
    s.status,
    s.messageDates.length,
    s.latestSubject,
    s.link,
    s.threadId,
  ];
  ledger.applications.appended.push(applicationRow);

  const entry: TrackedRow<ApplicationRow> = { rowIndex: null, row: applicationRow };
  const key = buildApplicationKey(s.company, s.role);
  if (key) ledger.applicationByKey.set(key, entry);
  ledger.applicationByThreadId.set(s.threadId, entry);

  if (s.status !== 'Applied') {
    ledger.statusHistory.push([s.company, s.role, 'Applied', s.status, s.latestDate, 'Email Sync']);
  }
}

/**
 * Updates a Thread already in the Email Log. Its log row's company/role (possibly hand-edited)
 * win over the snapshot's.
 */
function mergeKnownThread(
  ledger: MergeLedger,
  logEntry: TrackedRow<EmailLogRow>,
  s: ThreadSnapshot,
  lastSyncMs: number
): void {
  const logRow = logEntry.row;
  const oldLogStatus = parseApplicationStatus(logRow[EMAIL_LOG_COLUMNS.STATUS]);
  let logChanged = false;

  if (s.latestDate.getTime() > toTimestampMs(logRow[EMAIL_LOG_COLUMNS.DATE])) {
    logRow[EMAIL_LOG_COLUMNS.DATE] = s.latestDate;
    logRow[EMAIL_LOG_COLUMNS.SUBJECT] = s.latestSubject;
    logChanged = true;
  }
  if (s.status !== oldLogStatus && canReplaceStatus(oldLogStatus, s.status)) {
    logRow[EMAIL_LOG_COLUMNS.STATUS] = s.status;
    logChanged = true;
  }
  if (logChanged) markChanged(ledger.emailLog, logEntry);

  const company = logRow[EMAIL_LOG_COLUMNS.COMPANY];
  const role = logRow[EMAIL_LOG_COLUMNS.ROLE];
  const application = findApplication(ledger, company, role, s.threadId);
  if (!application) return;

  const messageDelta =
    lastSyncMs > 0 ? s.messageDates.filter((date) => date.getTime() > lastSyncMs).length : 0;

  applyApplicationUpdate(ledger, application, { ...s, company, role, messageDelta });
}

/**
 * Folds a Thread update into an Application row and records any Status transition.
 */
function applyApplicationUpdate(
  ledger: MergeLedger,
  entry: TrackedRow<ApplicationRow>,
  update: ApplicationUpdate
): void {
  const r = entry.row;
  const oldStatus = parseApplicationStatus(r[APPLICATIONS_COLUMNS.STATUS]);
  const currentHighest = parseApplicationStatus(r[APPLICATIONS_COLUMNS.HIGHEST_STAGE]);
  const { status, firstDate, latestDate, latestSubject, link, threadId, messageDelta } = update;

  const existingFirstMs = toTimestampMs(r[APPLICATIONS_COLUMNS.FIRST_DATE]);
  if (!existingFirstMs || firstDate.getTime() < existingFirstMs) {
    r[APPLICATIONS_COLUMNS.FIRST_DATE] = firstDate;
  }

  if (latestDate.getTime() >= toTimestampMs(r[APPLICATIONS_COLUMNS.LATEST_DATE])) {
    r[APPLICATIONS_COLUMNS.LATEST_DATE] = latestDate;
    r[APPLICATIONS_COLUMNS.LATEST_SUBJECT] = latestSubject;
    r[APPLICATIONS_COLUMNS.LINK] = link;
    r[APPLICATIONS_COLUMNS.THREAD_ID] = threadId;
  }

  r[APPLICATIONS_COLUMNS.HIGHEST_STAGE] = pickHigherStage(currentHighest, status);

  if (canReplaceStatus(oldStatus, status)) {
    r[APPLICATIONS_COLUMNS.STATUS] = status;
  }

  if (messageDelta > 0) {
    r[APPLICATIONS_COLUMNS.MSG_COUNT] = r[APPLICATIONS_COLUMNS.MSG_COUNT] + messageDelta;
  }

  markChanged(ledger.applications, entry);
  ledger.applicationByThreadId.set(threadId, entry);

  if (status !== 'Applied' && oldStatus !== status) {
    ledger.statusHistory.push([
      update.company || r[APPLICATIONS_COLUMNS.COMPANY],
      update.role || r[APPLICATIONS_COLUMNS.ROLE],
      oldStatus,
      status,
      latestDate,
      'Email Sync',
    ]);
  }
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
