/**
 * Compares two stage names against STAGE_RANK and returns the higher-ranked stage.
 * Defaults to currentStage on ties or if newStatus is unrecognized.
 *
 * @param {string} currentStage - The existing stage identifier.
 * @param {string} candidateStage - The incoming stage or status to evaluate.
 * @return {string} The stage with the higher rank.
 */
function pickHigherStage(currentStage, candidateStage) {
  const currentRank = STAGE_RANK[currentStage] ?? 1;
  const candidateRank = STAGE_RANK[candidateStage] ?? 0;

  return candidateRank > currentRank ? candidateStage : currentStage;
}

/**
 * Builds a normalized, lowercase composite key from a company and role.
 *
 * @param {string|number} company - The company name.
 * @param {string|number} role - The job role or title.
 * @return {string} Normalized composite key (e.g., "acme corp | software engineer").
 */
function buildAppKey(company, role) {
  return [company, role]
    .map(val => normalizeWhitespace(val))
    .filter(Boolean)
    .join(' | ');
}


/**
 * Collapses whitespace runs and trims leading/trailing spaces.
 *
 * @param {string | null | undefined} value - Raw input string.
 * @returns {string} Normalized string.
 */
function normalizeWhitespace(value) {
  return (value ?? '').replace(REGEX.normalize.whitespaceRun, ' ').trim();
}

/**
 * Converts a 1-based Google Sheets column index to a 0-based JS array index.
 *
 * @param {number} oneBasedCol - 1-based column number (e.g., Col A = 1).
 * @returns {number} 0-based array index.
 */
const colIdx = (oneBasedCol) => oneBasedCol - 1;