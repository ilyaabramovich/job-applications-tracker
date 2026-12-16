/**
 * Ordered progression ranks for application statuses.
 * Terminal/non-progressive statuses (e.g. 'Rejected') rank below 'Applied' (1)
 * so they never overwrite a previously reached stage.
 */
const STATUS_RANK = Object.freeze({
  Rejected: 0,
  Applied: 1,
  Hold: 2,
  Interview: 3,
  Offer: 4,
});

type ApplicationStatus = keyof typeof STATUS_RANK;

/**
 * Validates an unknown cell value against STATUS_RANK, returning it as an
 * ApplicationStatus or falling back to 'Applied' if unrecognized.
 */
function parseApplicationStatus(value: unknown): ApplicationStatus {
  return isApplicationStatus(value) ? value : 'Applied';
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

/** A detected 'Applied' never overwrites a later Status. */
function canReplaceStatus(fromStatus: ApplicationStatus, toStatus: ApplicationStatus): boolean {
  return toStatus !== 'Applied' || fromStatus === 'Applied';
}
