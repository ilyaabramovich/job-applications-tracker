/**
 * Synchronizes labeled Gmail job-application threads into the Email Log,
 * Applications, and Status History Google Sheets using batched reads and writes.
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
    const searchQuery = buildSearchQuery(lastSyncMs);

    const threads = fetchThreads(searchQuery);
    Logger.log(`syncApplications: query "${searchQuery}" returned ${threads.length} thread(s)`);
    if (!threads.length) return;

    // Process oldest-to-newest so FIRST_DATE, LATEST_DATE, and Status History stay chronological.
    threads.reverse();

    const existing: ExistingRows = {
      emailLog: emailLogTable.read(),
      applications: applicationsTable.read(),
    };
    const loggedThreadIds = new Set(existing.emailLog.map((row) => row[EMAIL_LOG_COLUMNS.THREAD_ID]));

    const snapshots: ThreadSnapshot[] = [];
    let maxSeenDateMs = lastSyncMs;
    let skipped = 0;

    for (const thread of threads) {
      const lastMessageMs = thread.getLastMessageDate()?.getTime() ?? 0;
      if (lastMessageMs > maxSeenDateMs) maxSeenDateMs = lastMessageMs;

      // Skip before getMessages(): unchanged threads would cost Gmail quota for no changes.
      if (loggedThreadIds.has(thread.getId()) && lastSyncMs > 0 && lastMessageMs <= lastSyncMs) {
        skipped++;
        continue;
      }

      const snapshot = toThreadSnapshot(thread);
      if (snapshot) {
        snapshots.push(snapshot);
      } else {
        Logger.log(`WARN: syncApplications: thread ${thread.getId()} has no messages, skipping`);
      }
    }

    const changes = mergeThreads(existing, snapshots, lastSyncMs);

    Logger.log(
      `syncApplications: processed ${snapshots.length}, skipped ${skipped} unchanged; ` +
        `email log +${changes.emailLog.appended.length}/~${changes.emailLog.updated.size}, ` +
        `applications +${changes.applications.appended.length}/~${changes.applications.updated.size}, ` +
        `status history +${changes.statusHistory.length}`
    );

    emailLogTable.write(changes.emailLog);
    applicationsTable.write(changes.applications);
    statusHistoryTable.append(changes.statusHistory);

    if (maxSeenDateMs > lastSyncMs) {
      props.setProperty('LAST_SYNC_MS', String(maxSeenDateMs));
      Logger.log(`syncApplications: LAST_SYNC_MS -> ${new Date(maxSeenDateMs).toISOString()}`);
    }
  } catch (err) {
    Logger.log('ERROR: syncApplications failed: %s', err instanceof Error ? err.stack : err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}
