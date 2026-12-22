const DEFAULT_LABEL_NAME = 'Job-Applications';
const LABEL_NAME_PROPERTY = 'LABEL_NAME';
const THREADS_PAGE_SIZE = 500;
const SEARCH_OVERLAP_SECONDS = 300;

/** The Gmail label to sync: script property LABEL_NAME, or Job-Applications when it is unset or blank. */
function getLabelName(): string {
  return (
    PropertiesService.getScriptProperties().getProperty(LABEL_NAME_PROPERTY)?.trim() || DEFAULT_LABEL_NAME
  );
}

/**
 * Lists labelled Threads with a message since `sinceMs` (all of them when `sinceMs` is 0), newest first.
 * Looks back an extra overlap window for Gmail's indexing delay, so it may return Threads with no new message.
 */
function listThreadsSince(sinceMs: number): GoogleAppsScript.Gmail.GmailThread[] {
  const afterSeconds = Math.max(0, Math.floor(sinceMs / 1000) - SEARCH_OVERLAP_SECONDS);
  // Gmail search writes spaces in a label name as dashes.
  const label = `label:${getLabelName().replace(/\s+/g, '-')}`;
  const searchQuery = sinceMs > 0 ? `${label} after:${afterSeconds}` : label;

  const threads: GoogleAppsScript.Gmail.GmailThread[] = [];
  for (let start = 0; ; start += THREADS_PAGE_SIZE) {
    const batch = GmailApp.search(searchQuery, start, THREADS_PAGE_SIZE);
    threads.push(...batch);
    if (batch.length < THREADS_PAGE_SIZE) break;
  }

  console.log(`listThreadsSince: query "${searchQuery}" returned ${threads.length} thread(s)`);
  return threads;
}

/**
 * Reads a Gmail thread and its messages into a plain ThreadSnapshot, parsing company, role and status.
 * Returns `null` for a thread with no messages.
 */
function toThreadSnapshot(
  thread: GoogleAppsScript.Gmail.GmailThread,
  messages: GoogleAppsScript.Gmail.GmailMessage[],
): ThreadSnapshot | null {
  const firstMessage = messages[0];
  const latestMessage = messages[messages.length - 1];
  if (!firstMessage || !latestMessage) return null;

  const subject = (firstMessage.getSubject() || '').trim();
  const sender = (firstMessage.getFrom() || '').trim();
  const firstBody = firstMessage.getPlainBody() || '';
  const latestBody = firstMessage === latestMessage ? firstBody : latestMessage.getPlainBody() || '';
  const bodyForRole = firstMessage === latestMessage ? firstBody : `${firstBody} ${latestBody}`;

  return {
    threadId: thread.getId(),
    company: extractCompany(sender, subject),
    role: extractRole(subject, bodyForRole),
    status: detectThreadStatus(messages, firstBody, latestBody),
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
 * non-'Applied' status, defaulting to 'Applied'. Takes the first and latest bodies,
 * already read for the role, so only the messages in between are read here.
 */
function detectThreadStatus(
  messages: GoogleAppsScript.Gmail.GmailMessage[],
  firstBody: string,
  latestBody: string,
): ApplicationStatus {
  for (const [i, message] of [...messages.entries()].reverse()) {
    const body = i === messages.length - 1 ? latestBody : i === 0 ? firstBody : message.getPlainBody() || '';
    const text = `${message.getSubject() || ''} ${body}`.trim();
    const status = detectStatus(text);
    if (status !== 'Applied') return status;
  }

  return 'Applied';
}
