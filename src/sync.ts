/** Script property holding the Last sync time, in epoch ms. */
const LAST_SYNC_PROPERTY = 'LAST_SYNC_MS';

/**
 * How long a Sync run reads Threads before it stops and writes what it has.
 * Apps Script kills a run at 6 min, so this leaves room for the sheet reads and writes around it.
 */
const SYNC_TIME_BUDGET_MS = 4 * 60_000;

/** Threads read per bulk Gmail call. The time budget is checked between batches, so keep it small. */
const THREAD_BATCH_SIZE = 50;

type SyncRun = {
  changes: MergeResult;
  /** The Last sync time to store for the next Sync run. */
  nextSyncMs: number;
  stats: { processed: number; skipped: number };
};

/**
 * Sync run: reads the Threads that changed since `lastSyncMs` from Gmail and folds them into the
 * existing rows. Writes nothing; returns the row changes and the next Last sync time.
 */
function runSync(existing: ExistingRows, lastSyncMs: number): SyncRun {
  // Oldest first, so FIRST_DATE, LATEST_DATE and Status History stay chronological.
  const threads = listThreadsSince(lastSyncMs).reverse();
  const loggedThreadIds = new Set(existing.emailLog.map((row) => row[EMAIL_LOG_COLUMNS.THREAD_ID]));
  const deadlineMs = Date.now() + SYNC_TIME_BUDGET_MS;

  const updates: ThreadUpdate[] = [];
  let nextSyncMs = lastSyncMs;
  let skipped = 0;

  for (let start = 0; start < threads.length; start += THREAD_BATCH_SIZE) {
    // Out of time: keep what's read. Threads go oldest first, so nextSyncMs is a safe checkpoint
    // and the next Sync run picks up the rest.
    if (Date.now() > deadlineMs) {
      Logger.log(
        `WARN: runSync: time budget used, ${threads.length - start} thread(s) left for the next run`,
      );
      break;
    }

    const batch = threads.slice(start, start + THREAD_BATCH_SIZE);
    // Skip before reading messages: unchanged Threads would cost Gmail quota for no changes.
    const changed = batch.filter((thread) => {
      const lastMessageMs = thread.getLastMessageDate()?.getTime() ?? 0;
      nextSyncMs = Math.max(nextSyncMs, lastMessageMs);
      return !(loggedThreadIds.has(thread.getId()) && lastSyncMs > 0 && lastMessageMs <= lastSyncMs);
    });
    skipped += batch.length - changed.length;
    if (changed.length === 0) continue;

    // One bulk read per batch instead of a getMessages() call per Thread.
    const messagesByThread = GmailApp.getMessagesForThreads(changed);
    changed.forEach((thread, i) => {
      const snapshot = toThreadSnapshot(thread, messagesByThread[i] ?? []);
      if (!snapshot) {
        Logger.log(`WARN: runSync: thread ${thread.getId()} has no messages, skipping`);
        return;
      }

      // A logged Thread's messages up to the Last sync time are already counted.
      // With no Last sync time there is no way to tell, so count none.
      const newMessageCount = !loggedThreadIds.has(snapshot.threadId)
        ? snapshot.messageDates.length
        : lastSyncMs > 0
          ? snapshot.messageDates.filter((date) => date.getTime() > lastSyncMs).length
          : 0;

      updates.push({ ...snapshot, newMessageCount });
    });
  }

  return {
    changes: mergeThreads(existing, updates),
    nextSyncMs,
    stats: { processed: updates.length, skipped },
  };
}

/**
 * A Status edited by hand while the Sync run was working wins over the run's stale copy of the row.
 * onEdit (waiting on the lock) records that edit's Status transition once the run ends.
 * ponytail: matches rows by index, so deleting rows mid-sync still misplaces writes.
 */
function keepStatusEditsMadeDuringSync(
  updated: Map<number, ApplicationRow>,
  before: readonly Readonly<ApplicationRow>[],
  now: readonly Readonly<ApplicationRow>[],
): void {
  const STATUS = APPLICATIONS_COLUMNS.STATUS;
  for (const [rowIndex, row] of updated) {
    const current = now[rowIndex]?.[STATUS];
    if (current !== undefined && current !== before[rowIndex]?.[STATUS]) row[STATUS] = current;
  }
}

/**
 * Runs `fn` holding the script lock. Returns false, without running it, if the lock stays busy.
 */
function withScriptLock(caller: string, fn: () => void): boolean {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10_000)) {
    Logger.log(`WARN: ${caller}: another sync holds the lock, skipping run`);
    return false;
  }

  try {
    fn();
    return true;
  } catch (err) {
    Logger.log('ERROR: %s failed: %s', caller, err instanceof Error ? err.stack : err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Synchronizes labeled Gmail job-application threads into the Email Log,
 * Applications, and Status History sheets. Holds the script lock.
 */
function syncApplications(): void {
  withScriptLock('syncApplications', syncApplicationsLocked);
}

/** Reads the stored Last sync time. Missing or malformed gives 0, which re-reads every Thread. */
function parseLastSyncMs(stored: string | null): number {
  if (!stored) return 0;
  const ms = Number(stored);
  if (Number.isFinite(ms) && ms >= 0) return ms;
  Logger.log(`WARN: ${LAST_SYNC_PROPERTY} "${stored}" is not a time in ms, re-reading every thread`);
  return 0;
}

/**
 * The Sync run's reads and writes, and storing the Last sync time. Caller must hold the script lock.
 */
function syncApplicationsLocked(): void {
  const emailLogTable = openTable(EMAIL_LOG_TABLE);
  const applicationsTable = openTable(APPLICATIONS_TABLE);
  const statusHistoryTable = openTable(STATUS_HISTORY_TABLE);

  const props = PropertiesService.getScriptProperties();
  const lastSyncMs = parseLastSyncMs(props.getProperty(LAST_SYNC_PROPERTY));

  const applications = applicationsTable.read();
  const { changes, nextSyncMs, stats } = runSync(
    { emailLog: emailLogTable.read(), applications },
    lastSyncMs,
  );

  Logger.log(
    `syncApplications: processed ${stats.processed}, skipped ${stats.skipped} unchanged; ` +
      `email log +${changes.emailLog.appended.length}/~${changes.emailLog.updated.size}, ` +
      `applications +${changes.applications.appended.length}/~${changes.applications.updated.size}, ` +
      `status history +${changes.statusHistory.length}`,
  );

  keepStatusEditsMadeDuringSync(changes.applications.updated, applications, applicationsTable.read());
  // Email Log last: a logged Thread counts as processed, so if an earlier write fails the next
  // Sync run redoes the Thread rather than skipping its Application.
  applicationsTable.write(changes.applications);
  statusHistoryTable.append(changes.statusHistory);
  emailLogTable.write(changes.emailLog);

  if (nextSyncMs > lastSyncMs) {
    props.setProperty(LAST_SYNC_PROPERTY, String(nextSyncMs));
    Logger.log(`syncApplications: ${LAST_SYNC_PROPERTY} -> ${new Date(nextSyncMs).toISOString()}`);
  }
}
