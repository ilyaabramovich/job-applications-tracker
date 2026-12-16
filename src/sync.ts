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

  const updates: ThreadUpdate[] = [];
  let nextSyncMs = lastSyncMs;
  let skipped = 0;

  for (const thread of threads) {
    const threadId = thread.getId();
    const isLogged = loggedThreadIds.has(threadId);
    const lastMessageMs = thread.getLastMessageDate()?.getTime() ?? 0;
    nextSyncMs = Math.max(nextSyncMs, lastMessageMs);

    // Skip before getMessages(): unchanged Threads would cost Gmail quota for no changes.
    if (isLogged && lastSyncMs > 0 && lastMessageMs <= lastSyncMs) {
      skipped++;
      continue;
    }

    const snapshot = toThreadSnapshot(thread);
    if (!snapshot) {
      Logger.log(`WARN: runSync: thread ${threadId} has no messages, skipping`);
      continue;
    }

    // A logged Thread's messages up to the Last sync time are already counted.
    // With no Last sync time there is no way to tell, so count none.
    const newMessageCount = !isLogged
      ? snapshot.messageDates.length
      : lastSyncMs > 0
        ? snapshot.messageDates.filter((date) => date.getTime() > lastSyncMs).length
        : 0;

    updates.push({ ...snapshot, newMessageCount });
  }

  return {
    changes: mergeThreads(existing, updates),
    nextSyncMs,
    stats: { processed: updates.length, skipped },
  };
}

/**
 * Synchronizes labeled Gmail job-application threads into the Email Log,
 * Applications, and Status History sheets. Holds the script lock and stores the Last sync time.
 */
function syncApplications(): void {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10_000)) {
    Logger.log('WARN: syncApplications: another sync holds the lock, skipping run');
    return;
  }

  try {
    const emailLogTable = openTable(EMAIL_LOG_TABLE);
    const applicationsTable = openTable(APPLICATIONS_TABLE);
    const statusHistoryTable = openTable(STATUS_HISTORY_TABLE);

    const props = PropertiesService.getScriptProperties();
    const lastSyncMs = Number(props.getProperty('LAST_SYNC_MS') || 0);

    const { changes, nextSyncMs, stats } = runSync(
      { emailLog: emailLogTable.read(), applications: applicationsTable.read() },
      lastSyncMs
    );

    Logger.log(
      `syncApplications: processed ${stats.processed}, skipped ${stats.skipped} unchanged; ` +
        `email log +${changes.emailLog.appended.length}/~${changes.emailLog.updated.size}, ` +
        `applications +${changes.applications.appended.length}/~${changes.applications.updated.size}, ` +
        `status history +${changes.statusHistory.length}`
    );

    emailLogTable.write(changes.emailLog);
    applicationsTable.write(changes.applications);
    statusHistoryTable.append(changes.statusHistory);

    if (nextSyncMs > lastSyncMs) {
      props.setProperty('LAST_SYNC_MS', String(nextSyncMs));
      Logger.log(`syncApplications: LAST_SYNC_MS -> ${new Date(nextSyncMs).toISOString()}`);
    }
  } catch (err) {
    Logger.log('ERROR: syncApplications failed: %s', err instanceof Error ? err.stack : err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}
