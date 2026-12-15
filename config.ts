
/**
 * 1-based column indices for the Email Log sheet (aligned with Google Sheets APIs).
 */
const LOG_COLS = Object.freeze({
  DATE: 1,       // Col A
  COMPANY: 2,    // Col B
  ROLE: 3,       // Col C
  SUBJECT: 4,    // Col D
  STATUS: 5,     // Col E
  SENDER: 6,     // Col F
  LINK: 7,       // Col G
  THREAD_ID: 8,  // Col H
  APP_KEY: 9,    // Col I
  TOTAL: 9,
});

/**
 * 1-based column indices for the Applications sheet (aligned with Google Sheets APIs).
 */
const APP_COLS = Object.freeze({
  FIRST_DATE: 1,     // Col A
  LATEST_DATE: 2,    // Col B
  COMPANY: 3,        // Col C
  ROLE: 4,           // Col D
  HIGHEST_STAGE: 5,  // Col E
  STATUS: 6,         // Col F
  MSG_COUNT: 7,      // Col G
  LATEST_SUBJECT: 8, // Col H
  LINK: 9,           // Col I
  THREAD_ID: 10,     // Col J
  APP_KEY: 11,       // Col K
  TOTAL: 11,
});

/**
 * 1-based column indices for the Status History sheet.
 */
const HISTORY_COLS = Object.freeze({
  APP_KEY: 1,    // Col A
  COMPANY: 2,    // Col B
  ROLE: 3,       // Col C
  FROM_STATUS: 4,// Col D
  TO_STATUS: 5,  // Col E
  DATE: 6,       // Col F
  SOURCE: 7,     // Col G
  TOTAL: 7,
});

type ApplicationStatus = 'Hold' | 'Rejected' | 'Offer' | 'Interview' | 'Applied'

/**
 * @typedef {'Hold' | 'Rejected' | 'Offer' | 'Interview' | 'Applied'} ApplicationStatus
 */

/**
 * @property {ApplicationStatus} status - The status returned if any rule condition matches.
 * @property {string[]} [phrases] - Substrings to match against normalized text.
 * @property {RegExp[]} [patterns] - Regular expressions to test against normalized text.
 */

const SHEETS = Object.freeze({
  emailLog: 'Email Log',
  applications: 'Applications',
  statusHistory: 'Status History'
});

const LABEL_NAME = 'Job-Applications';
const THREADS_COUNT = 500;

const GENERIC_AT_DOMAINS = [
  'greenhouse-mail.io',
  'ashbyhq.com',
  'lever.co',
  'workablemail.com',
  'bamboohr.com',
  'hibob.com',
  'hunterhrms.com',
  'oraclecloud.com',
  'jobs2web.com',
  'manatal.com',
  'rippling.com',
  'gmail.com'
];

const IGNORED_DOMAIN_TOKENS = new Set([
  'no-reply', 'noreply', 'mail', 'careers', 'joinus', 'hire',
  'app', 'ats', 'com', 'co', 'il', 'io', 'ai', 'vc', 'security'
]);

const KNOWN_COMPANIES = new Map([
  ['catonetworks', 'Cato Networks'],
  ['risecodes', 'Rise'],
  ['jeenai', 'Jeen.ai'],
  ['solaredge', 'SolarEdge'],
  ['oligosecurity', 'Oligo Security'],
  ['globale', 'Global-e'],
  ['global-e', 'Global-e'],
  ['cglms', 'Colmex'],
  ['israeltechguard', 'Israel Tech Guard'],
  ['bondsports', 'Bond Sports'],
  ['razorlabs', 'Razor Labs'],
  ['noveesecurity', 'Novee Security'],
  ['hyperguest', 'HyperGuest'],
  ['linxsecurity', 'Linx Security'],
  ['legitsecurity', 'Legit Security'],
  ['blackrabbit', 'Black Rabbit']
]);

const STAGE_RANK = Object.freeze({
  'Applied': 1,
  'Hold': 2,
  'Interview': 3,
  'Offer': 4
});

// Pre-compiled Frozen Regex Groups
const REGEX = Object.freeze({
  normalize: Object.freeze({
    whitespaceRun: /\s+/g,
    curlySingleQuotes: /[’‘]/g,
    edgePunctuation: /^[,.\-–—:|!?\s]+|[,.\-–—:|!?\s]+$/g,
    trailingDashSuffix: /\s+(?:[-–—])\s+(?![^(]*\)).*$/,
    mergedTitleAtSuffix: /\b(engineer|developer)at\b.*/i
  }),
  role: Object.freeze({
    titleKeywords: /\b(engineer|developer|scientist|architect|manager|lead|analyst|programmer|devops|sre|fullstack|full[- ]?stack|backend|back[- ]?end|frontend|front[- ]?end|ai|ml)\b/i,
    genericTerms: /\b(?:position|role|software)\b/i,
    subjectApplyingFor: /\bapplying\s+(?:for|to)\s+(?:the\s+|our\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:at|with|@)\b|$)/i,
    subjectInterestIn: /\binterest in\s+(?:the\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:with|at)\b)/i,
    subjectStandaloneTitle: /^(?:Senior\s+|Staff\s+|Lead\s+|Principal\s+|Junior\s+)?(?:Full[- ]?Stack|Backend|Back[- ]?End|Frontend|Front[- ]?End|Software|AI|ML)?\s*(?:Engineer|Developer|Architect)$/i,
    bodyApplication: /\b(?:interest\s+in|submitting\s+your\s+resume\s+for|submitted\s+your\s+resume\s+for|application\s+(?:for|to)|applying\s+(?:for|to))\s+(?:the\s+|our\s+)?((?:(?!\band\s+for\b|\binterest\s+in\b)[A-Za-z0-9/\-&()|,\s]){2,80}?)\s+(?:position|role|job)\b/i,
    bodyThanksForApplying: /\b(?:thanks|thank you)\s+for\s+applying\s+(?:for|to)\s+(?:the\s+|our\s+)?((?:\([^)]*\)|[^,.!])+?)\s+at\s+[A-Z]/i,
    bodyReceivedApplication: /\breceived\s+your\s+application\s+for\s+(?:the\s+|our\s+)?((?:\([^)]*\)|[^,.!])+?)(?=\s*(?:,|(?:\s+and\s+we\b)|\.|!|$))/i
  }),
  company: Object.freeze({
    subjectPrepositions: Object.freeze([
      /\b(?:at|@)\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,40}?)(?:\s*[-|!?.]|$)/i,
      /\bto\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,35}?)(?:\s*[-|!?.]|$)/i
    ]),
    subjectApplicationFor: /\byour application for\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,35}?)(?:\s*[-|!?.]|$)/i,
    comeetSubdomain: /^([^.]+)\.comeet-notifications\.com$/
  }),
  sender: Object.freeze({
    displayName: /^"?([^"<]+)"?\s*</,
    viaAtsSuffix: /\s*\(via\s+[^)]+\)\s*$/i,
    hiringTeamSuffix: /\s+hiring team$/i,
    genericDisplayName: /^(workable|no-reply|noreply|greenhouse|spark hire|via bob)$/i,
    hebrewOnly: /^[א-ת\s]+$/,
    angleBracketEmail: /<([^>]+)>/
  }),
  status: Object.freeze({
    interviewSignals: Object.freeze([
      /\b(?:invite|inviting)\s+you\s+(?:to|for)\s+(?:an?\s+)?interview\b/,
      /\bschedule\s+(?:your|an?|the)\s+(?:first|initial|intro|introductory|technical|hr|recruiter|phone|video)?\s*(?:interview|call|chat)\b(?!\s+(?:if|should|when)\b)/,
      /\b(?:book|pick|select|choose)\s+(?:a\s+)?(?:time|slot)\b/,
      /\bshare\s+your\s+availability\b/,
      /\bwhat\s+(?:times|days)\s+work\b/,
      /\bcalendly\.com\b/,
      /\binterview\s+(?:invitation|confirmation|scheduled)\b/,
      /\bmove\s+forward\s+with\s+(?:an?\s+)?interview\b/
    ])
  })
});

const REJECTION_PHRASES = [
  'unfortunately',
  'regret to inform',
  'not moving forward',
  'not be moving forward',
  'not to move forward',
  'decided not to move forward',
  'other candidates',
  'move forward with other candidates',
  'rejected after resume review',
  'did not find a match',
  'found our match',
  'not quite the right fit',
  'not a perfect match',
  "won't be inviting",
  'will not be inviting',
  'not be inviting you to the next stage',
  'unable to move forward',
  'not able to move forward',
  'will not be proceeding'
];

/**
 * Ordered list of rules evaluated sequentially by priority.
 * @type {StatusRule[]}
 */
const STATUS_RULES = [
  {
    status: 'Hold',
    phrases: ['on hold', 'put on hold', 'processes on hold'],
  },
  {
    status: 'Rejected',
    phrases: REJECTION_PHRASES,
  },
  {
    status: 'Offer',
    phrases: ['pleased to offer', 'extend an offer', 'job offer', 'offer letter'],
  },
  {
    status: 'Interview',
    patterns: REGEX.status.interviewSignals,
  },
];

/**
 * @typedef {Object} RoleExtractionRule
 * @property {RegExp} pattern - Regex with a capture group for the role title (or full-match if `useFullMatch` is true).
 * @property {'subject' | 'body'} source - Which normalized text field to match against.
 * @property {number} [maxLength=Infinity] - Optional maximum character length for the candidate title.
 * @property {boolean} [useFullMatch=false] - Whether to evaluate the entire source string rather than capture group 1.
 * @property {(candidate: string) => string} [transform] - Optional cleanup function applied after validation.
 */

/**
 * Ordered extraction rules evaluated from highest-confidence subject patterns
 * down to email body fallback patterns.
 * @type {RoleExtractionRule[]}
 */
const ROLE_EXTRACTION_RULES = [
  {
    pattern: REGEX.role.subjectApplyingFor,
    source: 'subject',
    transform: (candidate) =>
      candidate
        .replace(REGEX.normalize.trailingDashSuffix, '')
        .replace(REGEX.normalize.mergedTitleAtSuffix, '$1')
        .trim(),
  },
  {
    pattern: REGEX.role.subjectInterestIn,
    source: 'subject',
  },
  {
    pattern: REGEX.role.subjectStandaloneTitle,
    source: 'subject',
    useFullMatch: true,
  },
  {
    pattern: REGEX.role.bodyApplication,
    source: 'body',
  },
  {
    pattern: REGEX.role.bodyThanksForApplying,
    source: 'body',
    maxLength: 85,
  },
  {
    pattern: REGEX.role.bodyReceivedApplication,
    source: 'body',
    maxLength: 85,
  },
];