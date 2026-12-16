const LABEL_NAME = 'Job-Applications';
const THREADS_PAGE_SIZE = 500;
const SEARCH_OVERLAP_SECONDS = 300;

/**
 * Lists labelled Threads with a message since `sinceMs` (all of them when `sinceMs` is 0), newest first.
 * Looks back an extra overlap window for Gmail's indexing delay, so it may return Threads with no new message.
 */
function listThreadsSince(sinceMs: number): GoogleAppsScript.Gmail.GmailThread[] {
  const afterSeconds = Math.max(0, Math.floor(sinceMs / 1000) - SEARCH_OVERLAP_SECONDS);
  const searchQuery = sinceMs > 0 ? `label:${LABEL_NAME} after:${afterSeconds}` : `label:${LABEL_NAME}`;

  const threads: GoogleAppsScript.Gmail.GmailThread[] = [];
  for (let start = 0; ; start += THREADS_PAGE_SIZE) {
    const batch = GmailApp.search(searchQuery, start, THREADS_PAGE_SIZE);
    threads.push(...batch);
    if (batch.length < THREADS_PAGE_SIZE) break;
  }

  Logger.log(`listThreadsSince: query "${searchQuery}" returned ${threads.length} thread(s)`);
  return threads;
}

/**
 * Reads a Gmail thread into a plain ThreadSnapshot, parsing company, role and status.
 * Returns `null` for a thread with no messages.
 */
function toThreadSnapshot(thread: GoogleAppsScript.Gmail.GmailThread): ThreadSnapshot | null {
  const messages = thread.getMessages();
  if (messages.length === 0) return null;

  const firstMessage = messages[0];
  const latestMessage = messages[messages.length - 1];

  const subject = (firstMessage.getSubject() || '').trim();
  const sender = (firstMessage.getFrom() || '').trim();
  const bodyForRole =
    firstMessage === latestMessage
      ? firstMessage.getPlainBody() || ''
      : `${firstMessage.getPlainBody() || ''} ${latestMessage.getPlainBody() || ''}`;

  return {
    threadId: thread.getId(),
    company: extractCompany(sender, subject),
    role: extractRole(subject, bodyForRole),
    status: detectThreadStatus(messages),
    firstDate: firstMessage.getDate(),
    latestDate: latestMessage.getDate(),
    latestSubject: (latestMessage.getSubject() || subject).trim(),
    sender,
    link: thread.getPermalink(),
    messageDates: messages.map((message) => message.getDate()),
  };
}

/**
 * Scans messages in a thread from newest to oldest and returns the latest
 * non-'Applied' status, defaulting to 'Applied'.
 */
function detectThreadStatus(messages: GoogleAppsScript.Gmail.GmailMessage[]): ApplicationStatus {
  for (let i = messages.length - 1; i >= 0; i--) {
    const message = messages[i];
    const text = `${message.getSubject() || ''} ${message.getPlainBody() || ''}`.trim();
    const status = detectStatus(text);
    if (status !== 'Applied') return status;
  }

  return 'Applied';
}
