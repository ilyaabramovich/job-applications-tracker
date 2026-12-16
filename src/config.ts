
type ColumnIndexMap<
  T extends readonly string[],
  Acc extends readonly unknown[] = []
> = T extends readonly [infer Head extends string, ...infer Tail extends readonly string[]]
  ? { readonly [K in Head]: Acc['length'] } & ColumnIndexMap<Tail, [...Acc, unknown]>
  : { readonly TOTAL: Acc['length'] };

/**
 * Builds a frozen 0-based column index map (plus literal `TOTAL`) from an ordered column list.
 * Defined here because GAS evaluates top-level initializers per file before `utils.ts`.
 */
function defineColumns<const T extends readonly string[]>(
  names: T & ('TOTAL' extends T[number] ? "Column name 'TOTAL' is reserved." : unknown)
): ColumnIndexMap<T> {
  const columns: Record<string, number> = { TOTAL: names.length };
  names.forEach((name, index) => {
    columns[name] = index;
  });
  return Object.freeze(columns) as unknown as ColumnIndexMap<T>;
}

/**
 * A mutable row tuple whose cell types follow `Names` order, looked up by name in `Shape`.
 * Deriving rows from the column list means reordering columns can't desync the types.
 */
type RowOf<Names extends readonly string[], Shape extends Record<Names[number], unknown>> = {
  -readonly [I in keyof Names]: Shape[Names[I] & keyof Shape];
};

/** Ordered column names for the Email Log sheet. */
const EMAIL_LOG_COLUMN_NAMES = [
  'DATE',       // Col A
  'COMPANY',    // Col B
  'ROLE',       // Col C
  'SUBJECT',    // Col D
  'STATUS',     // Col E
  'SENDER',     // Col F
  'LINK',       // Col G
  'THREAD_ID',  // Col H
  'KEY',        // Col I
] as const;

/**
 * 0-based array column indices (plus `TOTAL`) for the Email Log sheet.
 */
const EMAIL_LOG_COLUMNS = defineColumns(EMAIL_LOG_COLUMN_NAMES);

/** Ordered column names for the Applications sheet. */
const APPLICATIONS_COLUMN_NAMES = [
  'FIRST_DATE',     // Col A
  'LATEST_DATE',    // Col B
  'COMPANY',        // Col C
  'ROLE',           // Col D
  'HIGHEST_STAGE',  // Col E
  'STATUS',         // Col F
  'MSG_COUNT',      // Col G
  'LATEST_SUBJECT', // Col H
  'LINK',           // Col I
  'THREAD_ID',      // Col J
  'KEY',            // Col K
] as const;

/**
 * 0-based array column indices (plus `TOTAL`) for the Applications sheet.
 */
const APPLICATIONS_COLUMNS = defineColumns(APPLICATIONS_COLUMN_NAMES);

/** Ordered column names for the Status History sheet. */
const STATUS_HISTORY_COLUMN_NAMES = [
  'KEY',     // Col A
  'COMPANY',     // Col B
  'ROLE',        // Col C
  'FROM_STATUS', // Col D
  'TO_STATUS',   // Col E
  'DATE',        // Col F
  'SOURCE',      // Col G
] as const;

/**
 * 0-based array column indices (plus `TOTAL`) for the Status History sheet.
 */
const STATUS_HISTORY_COLUMNS = defineColumns(STATUS_HISTORY_COLUMN_NAMES);

/**
 * Ordered progression ranks for application statuses.
 * Terminal/non-progressive statuses (e.g. 'Rejected') rank below 'Applied' (1)
 * so they never overwrite a previously reached stage.
 */
const STAGE_RANK = Object.freeze({
  Rejected: 0,
  Applied: 1,
  Hold: 2,
  Interview: 3,
  Offer: 4,
});

type ApplicationStatus = keyof typeof STAGE_RANK;

type SheetDate = GoogleAppsScript.Base.Date | Date;
type StatusHistorySource = 'Email Sync' | 'onEdit';

type EmailLogShape = {
  DATE: SheetDate | string;
  COMPANY: string;
  ROLE: string;
  SUBJECT: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  STATUS: string;
  SENDER: string;
  LINK: string;
  THREAD_ID: string;
  KEY: string;
};
type EmailLogRow = RowOf<typeof EMAIL_LOG_COLUMN_NAMES, EmailLogShape>;

type ApplicationShape = {
  FIRST_DATE: SheetDate | string;
  LATEST_DATE: SheetDate | string;
  COMPANY: string;
  ROLE: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  HIGHEST_STAGE: string;
  /** Raw cell text: may be any user-typed value; validate with parseApplicationStatus. */
  STATUS: string;
  MSG_COUNT: number;
  LATEST_SUBJECT: string;
  LINK: string;
  THREAD_ID: string;
  KEY: string;
};
type ApplicationRow = RowOf<typeof APPLICATIONS_COLUMN_NAMES, ApplicationShape>;

type StatusHistoryShape = {
  KEY: string;
  COMPANY: string;
  ROLE: string;
  FROM_STATUS: string;
  TO_STATUS: string;
  DATE: SheetDate | string;
  SOURCE: StatusHistorySource;
};
type StatusHistoryRow = RowOf<typeof STATUS_HISTORY_COLUMN_NAMES, StatusHistoryShape>;

type StatusRule = {
  /** The status returned if any rule condition matches. */
  status: ApplicationStatus;
} & (
  | {
      /** Substrings to match against normalized text. */
      phrases: readonly string[];
      /** Regular expressions to test against normalized text. */
      patterns?: readonly RegExp[];
    }
  | {
      /** Substrings to match against normalized text. */
      phrases?: readonly string[];
      /** Regular expressions to test against normalized text. */
      patterns: readonly RegExp[];
    }
);

const SHEETS = Object.freeze({
  emailLog: 'Email Log',
  applications: 'Applications',
  statusHistory: 'Status History'
});

const LABEL_NAME = 'Job-Applications';
const THREADS_COUNT = 500;

const GENERIC_AT_DOMAINS: readonly string[] = Object.freeze([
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
]);

const IGNORED_DOMAIN_TOKENS: ReadonlySet<string> = new Set([
  'no-reply', 'noreply', 'mail', 'careers', 'joinus', 'hire',
  'app', 'ats', 'com', 'co', 'il', 'io', 'ai', 'vc', 'security'
]);

const KNOWN_COMPANIES: ReadonlyMap<string, string> = new Map([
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

// Pre-compiled Frozen Regex Groups
const REGEX = Object.freeze({
  normalize: Object.freeze({
    whitespaceRun: /\s+/g,
    curlySingleQuotes: /[’‘]/g,
    edgePunctuation: /^[,.\-–—:|!?\s]+|[,.\-–—:|!?\s]+$/g,
    trailingDashSuffix: /\s+(?:[-–—])\s+(?![^(]*\)).*$/,
    mergedTitleAtSuffix: /\b(engineer|developer|scientist|architect|manager|lead|analyst|programmer)at\b.*/i,
    slugSeparators: /[-_\s]+/
  }),
  role: Object.freeze({
    titleKeywords: /\b(engineer|developer|scientist|architect|manager|lead|analyst|programmer|devops|sre|fullstack|full[- ]?stack|backend|back[- ]?end|frontend|front[- ]?end|ai|ml)\b/i,
    genericTerms: /\b(?:position|role|software)\b/i,
    subjectApplyingFor: /\bapplying\s+(?:for|to)\s+(?:the\s+|our\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:at|with|@)\b|$)/i,
    subjectInterestIn: /\binterest in\s+(?:the\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:with|at)\b)/i,
    subjectStandaloneTitle: /^(?:Senior\s+|Staff\s+|Lead\s+|Principal\s+|Junior\s+)?(?:Full[- ]?Stack|Backend|Back[- ]?End|Frontend|Front[- ]?End|Software|AI|ML)?\s*(?:Engineer|Developer|Architect)$/i,
    bodyApplication: /\b(?:interest\s+in|submitting\s+your\s+resume\s+for|submitted\s+your\s+resume\s+for|application\s+(?:for|to)|applying\s+(?:for|to))\s+(?:the\s+|our\s+)?((?:(?!\band\s+for\b|\binterest\s+in\b)[A-Za-z0-9/\-&()|,\s]){2,80}?)\s+(?:position|role|job)\b/i,
    bodyThanksForApplying: /\b[Tt]hank(?:s|\s+[Yy]ou)\s+for\s+applying\s+(?:for|to)\s+(?:the\s+|our\s+)?((?:\([^)]*\)|[^,.!])+?)\s+at\s+[A-Z]/,
    bodyReceivedApplication: /\breceived\s+your\s+application\s+for\s+(?:the\s+|our\s+)?((?:\([^)]*\)|[^,.!])+?)(?=\s*(?:,|\.|!|$|\band\s+we\b))/i
  }),
  company: Object.freeze({
    subjectPatterns: Object.freeze([
      /(?:\bat\b|@)\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,40}?)(?:\s*[-|!?.]|$)/i,
      /\b(?:applying|applied|application)\s+to\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,35}?)(?:\s*[-|!?.]|$)/i,
      /\byour application for\s+([A-Za-z0-9][A-Za-z0-9.\-&'\s]{1,35}?)(?:\s*[-|!?.]|$)/i
    ]),
    nonCompanyPhrases: /^(?:our|the|your|my|this|that|a|an)\b|\b(?:team|department|call|chat|meeting|interview|schedule)\b/i,
    publicSuffix: /\.(?:co|com|org|net|gov|edu)\.[a-z]{2}$|\.[a-z]{2,}$/,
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
    ]),
    rejectionSignals: Object.freeze([
      /\bunfortunately,?\s+we\s+(?:will\s+not|won't|cannot|can't|are\s+(?:unable|not\s+able))\b/,
    ]),
  })
});

const REJECTION_PHRASES: readonly string[] = Object.freeze([
  'regret to inform',
  'not moving forward',
  'not be moving forward',
  'not to move forward',
  'decided not to move forward',
  'other candidates',
  'rejected after resume review',
  'did not find a match',
  'found our match',
  'not quite the right fit',
  'not a perfect match',
  "won't be inviting",
  'not be inviting',
  'unable to move forward',
  'not able to move forward',
  'will not be proceeding'
]);

/**
 * Ordered list of rules evaluated sequentially by priority.
 */
const STATUS_RULES: readonly StatusRule[] = Object.freeze([
  {
    status: 'Rejected',
    phrases: REJECTION_PHRASES,
    patterns: REGEX.status.rejectionSignals,
  },
  {
    status: 'Hold',
    phrases: ['on hold', 'put on hold', 'processes on hold'],
  },
  {
    status: 'Offer',
    phrases: ['pleased to offer', 'extend an offer', 'job offer', 'offer letter'],
  },
  {
    status: 'Interview',
    patterns: REGEX.status.interviewSignals,
  },
]);

type RoleExtractionRule = {
  /** Regex with a capture group for the role title (or full-match if `useFullMatch` is true). */
  pattern: RegExp;
  /** Which normalized text field to match against. */
  source: 'subject' | 'body';
  /** Optional maximum character length for the candidate title (defaults to `Infinity`). */
  maxLength?: number;
  /** Whether to evaluate the entire source string rather than capture group 1 (defaults to `false`). */
  useFullMatch?: boolean;
  /** Optional cleanup function applied after validation. */
  transform?: (candidate: string) => string;
};

/**
 * Ordered extraction rules evaluated from highest-confidence subject patterns
 * down to email body fallback patterns.
 */
const ROLE_EXTRACTION_RULES: readonly RoleExtractionRule[] = Object.freeze([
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
]);