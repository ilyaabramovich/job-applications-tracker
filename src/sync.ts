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

    const existing: ExistingRows = {
      emailLog: readSheetRows(logSheet, EMAIL_LOG_COLUMNS.TOTAL, parseEmailLogRow),
      applications: readSheetRows(applicationsSheet, APPLICATIONS_COLUMNS.TOTAL, parseApplicationRow),
    };
    const loggedThreadIds = new Set(existing.emailLog.map((row) => row[EMAIL_LOG_COLUMNS.THREAD_ID]));

    const snapshots: ThreadSnapshot[] = [];
    let maxSeenDateMs = lastSyncMs;
    let skipped = 0;

    for (const thread of threads) {
      const lastMsgMs = thread.getLastMessageDate()?.getTime() ?? 0;
      if (lastMsgMs > maxSeenDateMs) maxSeenDateMs = lastMsgMs;

      // Skip before getMessages(): unchanged threads would cost Gmail quota for no changes.
      if (loggedThreadIds.has(thread.getId()) && lastSyncMs > 0 && lastMsgMs <= lastSyncMs) {
        skipped++;
        continue;
      }

      const snapshot = toThreadSnapshot(thread);
      if (snapshot) {
        snapshots.push(snapshot);
      } else {
        Logger.log(`WARN: syncJobApplications: thread ${thread.getId()} has no messages, skipping`);
      }
    }

    const changes = mergeThreads(existing, snapshots, lastSyncMs);

    Logger.log(
      `syncJobApplications: processed ${snapshots.length}, skipped ${skipped} unchanged; ` +
        `log +${changes.emailLog.appended.length}/~${changes.emailLog.updated.size}, ` +
        `applications +${changes.applications.appended.length}/~${changes.applications.updated.size}, ` +
        `status history +${changes.statusHistory.length}`
    );

    writeUpdatedRows(logSheet, changes.emailLog.updated, EMAIL_LOG_COLUMNS.TOTAL);
    writeUpdatedRows(applicationsSheet, changes.applications.updated, APPLICATIONS_COLUMNS.TOTAL);
    appendRows(logSheet, changes.emailLog.appended, EMAIL_LOG_COLUMNS.TOTAL);
    appendRows(applicationsSheet, changes.applications.appended, APPLICATIONS_COLUMNS.TOTAL);
    appendRows(historySheet, changes.statusHistory, STATUS_HISTORY_COLUMNS.TOTAL);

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
