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

/** A Thread snapshot plus how many of its messages its Application hasn't counted yet. */
type ThreadUpdate = ThreadSnapshot & { newMessageCount: number };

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
  emailLog: readonly Readonly<EmailLogRow>[];
  applications: readonly Readonly<ApplicationRow>[];
};

/** A row copy plus where it lives: its data row index, or `null` if it is queued for append. */
type TrackedRow<TRow> = { rowIndex: number | null; row: TRow };

type ApplicationUpdate = Omit<ThreadSnapshot, 'status'> & {
  newMessageCount: number;
  /** The Thread's new Status, or `null` if its Status didn't change (so a manual edit stands). */
  status: ApplicationStatus | null;
};

/**
 * Application merge: folds Thread updates (oldest first) into the existing Email Log and
 * Applications rows. Pure: inputs are not mutated; returns the row changes to write.
 */
function mergeThreads(existing: ExistingRows, threads: readonly ThreadUpdate[]): MergeResult {
  const ledger = new MergeLedger(existing);
  for (const snapshot of threads) ledger.merge(snapshot);
  return ledger.result();
}

/**
 * Working copy of the Email Log and Applications rows plus the changes made to them so far.
 * Never construct at load time: Apps Script classes are not hoisted across files.
 */
class MergeLedger {
  private readonly emailLog: TableChanges<EmailLogRow> = { updated: new Map(), appended: [] };
  private readonly applications: TableChanges<ApplicationRow> = { updated: new Map(), appended: [] };
  private readonly statusHistory: StatusHistoryRow[] = [];
  private readonly emailLogByThreadId = new Map<string, TrackedRow<EmailLogRow>>();
  private readonly applicationByKey = new Map<string, TrackedRow<ApplicationRow>>();
  private readonly applicationByThreadId = new Map<string, TrackedRow<ApplicationRow>>();

  constructor(existing: ExistingRows) {
    existing.emailLog.forEach((row, rowIndex) => {
      const threadId = row[EMAIL_LOG_COLUMNS.THREAD_ID];
      if (threadId) this.emailLogByThreadId.set(threadId, { rowIndex, row: [...row] });
    });

    existing.applications.forEach((row, rowIndex) => {
      const application: TrackedRow<ApplicationRow> = { rowIndex, row: [...row] };
      const key = buildApplicationKey(row[APPLICATIONS_COLUMNS.COMPANY], row[APPLICATIONS_COLUMNS.ROLE]);
      const threadId = row[APPLICATIONS_COLUMNS.THREAD_ID];
      if (key) this.applicationByKey.set(key, application);
      if (threadId) this.applicationByThreadId.set(threadId, application);
    });
  }

  merge(snapshot: ThreadUpdate): void {
    const emailLogEntry = this.emailLogByThreadId.get(snapshot.threadId);
    if (emailLogEntry) {
      this.mergeKnownThread(emailLogEntry, snapshot);
    } else {
      this.mergeNewThread(snapshot);
    }
  }

  result(): MergeResult {
    return { emailLog: this.emailLog, applications: this.applications, statusHistory: this.statusHistory };
  }

  /**
   * Finds the Application for a Thread: by Application key first, then by the Application's latest thread ID.
   */
  private findApplication(
    company: string,
    role: string,
    threadId: string,
  ): TrackedRow<ApplicationRow> | undefined {
    const key = buildApplicationKey(company, role);
    return (key ? this.applicationByKey.get(key) : undefined) ?? this.applicationByThreadId.get(threadId);
  }

  private mergeNewThread(snapshot: ThreadUpdate): void {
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
    this.emailLog.appended.push(emailLogRow);
    this.emailLogByThreadId.set(snapshot.threadId, { rowIndex: null, row: emailLogRow });

    // A new Thread starts at 'Applied', so only a later Status counts as a change.
    const threadStatus = snapshot.status === 'Applied' ? null : snapshot.status;
    const application = this.findApplication(snapshot.company, snapshot.role, snapshot.threadId);
    if (application) {
      this.applyApplicationUpdate(application, {
        ...snapshot,
        status: threadStatus,
      });
      return;
    }

    const { status, highestStage, transition } = transitionStatus(
      { status: 'Applied', highestStage: 'Applied' },
      snapshot.status,
      'Email Sync',
    );

    const applicationRow = toApplicationRow({
      FIRST_DATE: snapshot.firstDate,
      LATEST_DATE: snapshot.latestDate,
      COMPANY: snapshot.company,
      ROLE: snapshot.role,
      HIGHEST_STAGE: highestStage,
      STATUS: status,
      MESSAGE_COUNT: snapshot.newMessageCount,
      LATEST_SUBJECT: snapshot.latestSubject,
      LINK: snapshot.link,
      THREAD_ID: snapshot.threadId,
    });
    this.applications.appended.push(applicationRow);

    const newApplication: TrackedRow<ApplicationRow> = { rowIndex: null, row: applicationRow };
    const key = buildApplicationKey(snapshot.company, snapshot.role);
    if (key) this.applicationByKey.set(key, newApplication);
    this.applicationByThreadId.set(snapshot.threadId, newApplication);

    if (transition)
      this.recordStatusTransition(snapshot.company, snapshot.role, transition, snapshot.latestDate);
  }

  /**
   * Updates a Thread already in the Email Log. Its log row's company/role (possibly hand-edited)
   * win over the snapshot's.
   */
  private mergeKnownThread(emailLogEntry: TrackedRow<EmailLogRow>, snapshot: ThreadUpdate): void {
    const emailLogRow = emailLogEntry.row;
    const fromStatus = parseApplicationStatus(emailLogRow[EMAIL_LOG_COLUMNS.STATUS]);
    let emailLogChanged = false;

    if (snapshot.latestDate.getTime() > toTimestampMs(emailLogRow[EMAIL_LOG_COLUMNS.DATE])) {
      emailLogRow[EMAIL_LOG_COLUMNS.DATE] = snapshot.latestDate;
      emailLogRow[EMAIL_LOG_COLUMNS.SUBJECT] = snapshot.latestSubject;
      emailLogChanged = true;
    }
    const threadStatusChanged =
      snapshot.status !== fromStatus && canReplaceStatus(fromStatus, snapshot.status);
    if (threadStatusChanged) {
      emailLogRow[EMAIL_LOG_COLUMNS.STATUS] = snapshot.status;
      emailLogChanged = true;
    }
    if (emailLogChanged) markChanged(this.emailLog, emailLogEntry);

    const company = emailLogRow[EMAIL_LOG_COLUMNS.COMPANY];
    const role = emailLogRow[EMAIL_LOG_COLUMNS.ROLE];
    const application = this.findApplication(company, role, snapshot.threadId);
    if (!application) return;

    this.applyApplicationUpdate(application, {
      ...snapshot,
      company,
      role,
      status: threadStatusChanged ? snapshot.status : null,
    });
  }

  /**
   * Folds a Thread update into an Application row and records any Status transition.
   */
  private applyApplicationUpdate(application: TrackedRow<ApplicationRow>, update: ApplicationUpdate): void {
    const row = application.row;
    const { status, firstDate, latestDate, latestSubject, link, threadId, newMessageCount } = update;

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

    if (newMessageCount > 0) {
      row[APPLICATIONS_COLUMNS.MESSAGE_COUNT] = row[APPLICATIONS_COLUMNS.MESSAGE_COUNT] + newMessageCount;
    }

    markChanged(this.applications, application);
    this.applicationByThreadId.set(threadId, application);

    if (!status) return;

    const next = transitionStatus(
      {
        status: parseApplicationStatus(row[APPLICATIONS_COLUMNS.STATUS]),
        highestStage: parseApplicationStatus(row[APPLICATIONS_COLUMNS.HIGHEST_STAGE]),
      },
      status,
      'Email Sync',
    );
    row[APPLICATIONS_COLUMNS.STATUS] = next.status;
    row[APPLICATIONS_COLUMNS.HIGHEST_STAGE] = next.highestStage;

    if (next.transition) {
      this.recordStatusTransition(
        update.company || row[APPLICATIONS_COLUMNS.COMPANY],
        update.role || row[APPLICATIONS_COLUMNS.ROLE],
        next.transition,
        latestDate,
      );
    }
  }

  private recordStatusTransition(
    company: string,
    role: string,
    transition: NonNullable<StatusTransitionResult['transition']>,
    date: SheetDate,
  ): void {
    this.statusHistory.push(
      toStatusHistoryRow({
        COMPANY: company,
        ROLE: role,
        FROM_STATUS: transition.fromStatus,
        TO_STATUS: transition.toStatus,
        DATE: date,
        SOURCE: 'Email Sync',
      }),
    );
  }
}

function markChanged<TRow>(table: TableChanges<TRow>, entry: TrackedRow<TRow>): void {
  if (entry.rowIndex !== null) table.updated.set(entry.rowIndex, entry.row);
}

/**
 * Builds the in-memory Application key used to merge threads into one application.
 * Computed on demand, never stored, so edits to company/role take effect next sync.
 * (e.g., "acme corp | software engineer")
 */
function buildApplicationKey(company: string, role: string): string {
  return [company, role]
    .map((val) => normalizeWhitespace(val))
    .filter(Boolean)
    .join(' | ')
    .toLowerCase();
}
