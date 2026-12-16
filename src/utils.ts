/**
 * Validates an unknown cell value against STATUS_RANK, returning it as an
 * ApplicationStatus or falling back to `fallback` if unrecognized.
 */
function parseApplicationStatus(
  value: unknown,
  fallback: ApplicationStatus = 'Applied'
): ApplicationStatus {
  return isApplicationStatus(value) ? value : fallback;
}

function isApplicationStatus(value: unknown): value is ApplicationStatus {
  return typeof value === 'string' && Object.prototype.hasOwnProperty.call(STATUS_RANK, value);
}

/**
 * Compares two statuses against STATUS_RANK and returns the higher-ranked status.
 * Defaults to current on ties or if candidate is unrecognized.
 */
function pickHigherStage(
  current: ApplicationStatus,
  candidate: ApplicationStatus
): ApplicationStatus {
  return STATUS_RANK[candidate] > STATUS_RANK[current] ? candidate : current;
}

/**
 * Builds the in-memory Application key used to merge threads into one application.
 * Computed on demand, never stored, so edits to company/role take effect next sync.
 * (e.g., "acme corp | software engineer")
 */
function buildApplicationKey(company: string, role: string): string {
  return [company, role]
    .map(val => normalizeWhitespace(val))
    .filter(Boolean)
    .join(' | ')
    .toLowerCase();
}


/**
 * Collapses whitespace runs and trims leading/trailing spaces.
 */
function normalizeWhitespace(value?: string | null): string {
  if (!value) return '';
  
  return value.replace(REGEX.normalize.whitespaceRun, ' ').trim();
}
