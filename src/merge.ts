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
  emailLogByThreadId: Map<string, TrackedRow<EmailLogRow>>;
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
    const emailLogEntry = ledger.emailLogByThreadId.get(snapshot.threadId);
    if (emailLogEntry) {
      mergeKnownThread(ledger, emailLogEntry, snapshot, lastSyncMs);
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
    emailLogByThreadId: new Map(),
    applicationByKey: new Map(),
    applicationByThreadId: new Map(),
  };

  existing.emailLog.forEach((row, rowIndex) => {
    const threadId = row[EMAIL_LOG_COLUMNS.THREAD_ID];
    if (threadId) ledger.emailLogByThreadId.set(threadId, { rowIndex, row: [...row] as EmailLogRow });
  });

  existing.applications.forEach((row, rowIndex) => {
    const application: TrackedRow<ApplicationRow> = { rowIndex, row: [...row] as ApplicationRow };
    const key = buildApplicationKey(row[APPLICATIONS_COLUMNS.COMPANY], row[APPLICATIONS_COLUMNS.ROLE]);
    const threadId = row[APPLICATIONS_COLUMNS.THREAD_ID];
    if (key) ledger.applicationByKey.set(key, application);
    if (threadId) ledger.applicationByThreadId.set(threadId, application);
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
function canReplaceStatus(fromStatus: ApplicationStatus, toStatus: ApplicationStatus): boolean {
  return toStatus !== 'Applied' || fromStatus === 'Applied';
}

function mergeNewThread(ledger: MergeLedger, snapshot: ThreadSnapshot): void {
  const emailLogRow = toEmailLogRow({
    DATE: snapshot.latestDate,
    COMPANY: snapshot.company,
    ROLE: snapshot.role,
    SUBJECT: snapshot.latestSubject,
    STATUS: snapshot.status,
    SENDER: snapshot.sender,
    LINK: snapshot.link,
    THREAD_ID: snapshot.threadId,
  });
  ledger.emailLog.appended.push(emailLogRow);
  ledger.emailLogByThreadId.set(snapshot.threadId, { rowIndex: null, row: emailLogRow });

  const application = findApplication(ledger, snapshot.company, snapshot.role, snapshot.threadId);
  if (application) {
    applyApplicationUpdate(ledger, application, { ...snapshot, messageDelta: snapshot.messageDates.length });
    return;
  }

  const applicationRow = toApplicationRow({
    FIRST_DATE: snapshot.firstDate,
    LATEST_DATE: snapshot.latestDate,
    COMPANY: snapshot.company,
    ROLE: snapshot.role,
    HIGHEST_STAGE: pickHigherStage('Applied', snapshot.status),
    STATUS: snapshot.status,
    MESSAGE_COUNT: snapshot.messageDates.length,
    LATEST_SUBJECT: snapshot.latestSubject,
    LINK: snapshot.link,
    THREAD_ID: snapshot.threadId,
  });
  ledger.applications.appended.push(applicationRow);

  const newApplication: TrackedRow<ApplicationRow> = { rowIndex: null, row: applicationRow };
  const key = buildApplicationKey(snapshot.company, snapshot.role);
  if (key) ledger.applicationByKey.set(key, newApplication);
  ledger.applicationByThreadId.set(snapshot.threadId, newApplication);

  if (snapshot.status !== 'Applied') {
    recordStatusChange(ledger, snapshot.company, snapshot.role, 'Applied', snapshot.status, snapshot.latestDate);
  }
}

/**
 * Updates a Thread already in the Email Log. Its log row's company/role (possibly hand-edited)
 * win over the snapshot's.
 */
function mergeKnownThread(
  ledger: MergeLedger,
  emailLogEntry: TrackedRow<EmailLogRow>,
  snapshot: ThreadSnapshot,
  lastSyncMs: number
): void {
  const emailLogRow = emailLogEntry.row;
  const fromStatus = parseApplicationStatus(emailLogRow[EMAIL_LOG_COLUMNS.STATUS]);
  let emailLogChanged = false;

  if (snapshot.latestDate.getTime() > toTimestampMs(emailLogRow[EMAIL_LOG_COLUMNS.DATE])) {
    emailLogRow[EMAIL_LOG_COLUMNS.DATE] = snapshot.latestDate;
    emailLogRow[EMAIL_LOG_COLUMNS.SUBJECT] = snapshot.latestSubject;
    emailLogChanged = true;
  }
  if (snapshot.status !== fromStatus && canReplaceStatus(fromStatus, snapshot.status)) {
    emailLogRow[EMAIL_LOG_COLUMNS.STATUS] = snapshot.status;
    emailLogChanged = true;
  }
  if (emailLogChanged) markChanged(ledger.emailLog, emailLogEntry);

  const company = emailLogRow[EMAIL_LOG_COLUMNS.COMPANY];
  const role = emailLogRow[EMAIL_LOG_COLUMNS.ROLE];
  const application = findApplication(ledger, company, role, snapshot.threadId);
  if (!application) return;

  const messageDelta =
    lastSyncMs > 0 ? snapshot.messageDates.filter((date) => date.getTime() > lastSyncMs).length : 0;

  applyApplicationUpdate(ledger, application, { ...snapshot, company, role, messageDelta });
}

/**
 * Folds a Thread update into an Application row and records any Status transition.
 */
function applyApplicationUpdate(
  ledger: MergeLedger,
  application: TrackedRow<ApplicationRow>,
  update: ApplicationUpdate
): void {
  const row = application.row;
  const fromStatus = parseApplicationStatus(row[APPLICATIONS_COLUMNS.STATUS]);
  const currentHighest = parseApplicationStatus(row[APPLICATIONS_COLUMNS.HIGHEST_STAGE]);
  const { status, firstDate, latestDate, latestSubject, link, threadId, messageDelta } = update;

  const existingFirstMs = toTimestampMs(row[APPLICATIONS_COLUMNS.FIRST_DATE]);
  if (!existingFirstMs || firstDate.getTime() < existingFirstMs) {
    row[APPLICATIONS_COLUMNS.FIRST_DATE] = firstDate;
  }

  if (latestDate.getTime() >= toTimestampMs(row[APPLICATIONS_COLUMNS.LATEST_DATE])) {
    row[APPLICATIONS_COLUMNS.LATEST_DATE] = latestDate;
    row[APPLICATIONS_COLUMNS.LATEST_SUBJECT] = latestSubject;
    row[APPLICATIONS_COLUMNS.LINK] = link;
    row[APPLICATIONS_COLUMNS.THREAD_ID] = threadId;
  }

  row[APPLICATIONS_COLUMNS.HIGHEST_STAGE] = pickHigherStage(currentHighest, status);

  if (canReplaceStatus(fromStatus, status)) {
    row[APPLICATIONS_COLUMNS.STATUS] = status;
  }

  if (messageDelta > 0) {
    row[APPLICATIONS_COLUMNS.MESSAGE_COUNT] = row[APPLICATIONS_COLUMNS.MESSAGE_COUNT] + messageDelta;
  }

  markChanged(ledger.applications, application);
  ledger.applicationByThreadId.set(threadId, application);

  if (status !== 'Applied' && fromStatus !== status) {
    recordStatusChange(
      ledger,
      update.company || row[APPLICATIONS_COLUMNS.COMPANY],
      update.role || row[APPLICATIONS_COLUMNS.ROLE],
      fromStatus,
      status,
      latestDate
    );
  }
}

function recordStatusChange(
  ledger: MergeLedger,
  company: string,
  role: string,
  fromStatus: ApplicationStatus,
  toStatus: ApplicationStatus,
  date: SheetDate
): void {
  ledger.statusHistory.push(
    toStatusHistoryRow({
      COMPANY: company,
      ROLE: role,
      FROM_STATUS: fromStatus,
      TO_STATUS: toStatus,
      DATE: date,
      SOURCE: 'Email Sync',
    })
  );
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
