/**
 * Ordered progression ranks for application statuses.
 * Terminal/non-progressive statuses (e.g. 'Rejected') rank below 'Applied' (1)
 * so they never overwrite a previously reached stage.
 */
const STATUS_RANK = {
  Rejected: 0,
  Applied: 1,
  Hold: 2,
  Interview: 3,
  Offer: 4,
} as const;

type ApplicationStatus = keyof typeof STATUS_RANK;

/**
 * Validates an unknown cell value against STATUS_RANK, returning it as an
 * ApplicationStatus or falling back to 'Applied' if unrecognized (logged unless blank).
 */
function parseApplicationStatus(value: unknown): ApplicationStatus {
  if (isApplicationStatus(value)) return value;
  if (value) Logger.log(`WARN: "${String(value)}" is not a Status, treating it as Applied`);
  return 'Applied';
}

function isApplicationStatus(value: unknown): value is ApplicationStatus {
  return typeof value === 'string' && Object.prototype.hasOwnProperty.call(STATUS_RANK, value);
}

/**
 * Compares two statuses against STATUS_RANK and returns the higher-ranked status.
 * Defaults to current on ties or if candidate is unrecognized.
 */
function pickHigherStage(current: ApplicationStatus, candidate: ApplicationStatus): ApplicationStatus {
  return STATUS_RANK[candidate] > STATUS_RANK[current] ? candidate : current;
}

/** A detected 'Applied' never overwrites a later Status. */
function canReplaceStatus(fromStatus: ApplicationStatus, toStatus: ApplicationStatus): boolean {
  return toStatus !== 'Applied' || fromStatus === 'Applied';
}

type ApplicationStatusFields = { status: ApplicationStatus; highestStage: ApplicationStatus };

type StatusTransitionResult = ApplicationStatusFields & {
  /** The Status transition to record in Status History, or `null` if the Status didn't change. */
  transition: { fromStatus: ApplicationStatus; toStatus: ApplicationStatus } | null;
};

/**
 * Moves an Application towards `toStatus` and returns its new Status and Highest stage.
 * A manual edit always wins; an Email Sync never replaces a later Status with 'Applied'.
 */
function transitionStatus(
  current: ApplicationStatusFields,
  toStatus: ApplicationStatus,
  source: StatusHistorySource,
): StatusTransitionResult {
  const allowed = source === 'Manual Edit' || canReplaceStatus(current.status, toStatus);
  const status = allowed ? toStatus : current.status;

  return {
    status,
    highestStage: pickHigherStage(current.highestStage, status),
    transition: status === current.status ? null : { fromStatus: current.status, toStatus: status },
  };
}
