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

const GENERIC_SENDER_DOMAINS: readonly string[] = Object.freeze([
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
  }),
  role: Object.freeze({
    trailingDashSuffix: /\s+(?:[-–—])\s+(?![^(]*\)).*$/,
    mergedTitleAtSuffix: /\b(engineer|developer|scientist|architect|manager|lead|analyst|programmer)at\b.*/i,
    titleKeywords: /\b(engineer|developer|scientist|architect|manager|lead|analyst|programmer|devops|sre|fullstack|full[- ]?stack|backend|back[- ]?end|frontend|front[- ]?end|ai|ml)\b/i,
    genericTerms: /\b(?:position|role|software)\b/i,
    subjectApplyingFor: /\bapplying\s+(?:for|to)\s+(?:the\s+|our\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:at|with|@)\b|$)/i,
    subjectInterestIn: /\binterest in\s+(?:the\s+)?(.+?)(?:\s+(?:position|role|job)\b|\s+(?:with|at)\b)/i,
    subjectStandaloneTitle: /^((?:Senior\s+|Staff\s+|Lead\s+|Principal\s+|Junior\s+)?(?:Full[- ]?Stack|Backend|Back[- ]?End|Frontend|Front[- ]?End|Software|AI|ML)?\s*(?:Engineer|Developer|Architect))$/i,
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
    comeetSubdomain: /^([^.]+)\.comeet-notifications\.com$/,
    slugSeparators: /[-_\s]+/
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
  /** Regex whose capture group 1 is the role title. */
  pattern: RegExp;
  /** Which normalized text field to match against. */
  source: 'subject' | 'body';
  /** Optional maximum character length for the candidate title (defaults to `Infinity`). */
  maxLength?: number;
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
        .replace(REGEX.role.trailingDashSuffix, '')
        .replace(REGEX.role.mergedTitleAtSuffix, '$1')
        .trim(),
  },
  {
    pattern: REGEX.role.subjectInterestIn,
    source: 'subject',
  },
  {
    pattern: REGEX.role.subjectStandaloneTitle,
    source: 'subject',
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

/**
 * Extracts a role title from an email's subject and body text using a
 * prioritized set of extraction rules.
 */
function extractRole(subject?: string | null, bodyText?: string | null): string {
  const sources = {
    subject: normalizeWhitespace(subject),
    body: normalizeWhitespace(bodyText),
  };

  for (const rule of ROLE_EXTRACTION_RULES) {
    const candidate = matchRoleRule(sources[rule.source], rule);
    if (candidate) return candidate;
  }

  return '';
}

/**
 * Evaluates a single role extraction rule against normalized text.
 */
function matchRoleRule(text: string, rule: RoleExtractionRule): string | null {
  if (!text) return null;

  const rawCandidate = text.match(rule.pattern)?.[1];
  if (!rawCandidate) return null;

  let candidate = rawCandidate.trim().replace(REGEX.normalize.edgePunctuation, '').trim();
  if (rule.transform) {
    candidate = rule.transform(candidate);
  }

  const maxLength = rule.maxLength ?? Infinity;
  if (!candidate || candidate.length > maxLength || !REGEX.role.titleKeywords.test(candidate)) {
    return null;
  }

  return candidate;
}

/**
 * Detects the current job application status from email or message text.
 * Defaults to 'Applied' when no rule matches.
 */
function detectStatus(text?: string | null): ApplicationStatus {
  const normalized = normalizeWhitespace(text)
    .replace(REGEX.normalize.curlySingleQuotes, "'")
    .toLowerCase();

  const match = STATUS_RULES.find(
    ({ phrases, patterns }) =>
      phrases?.some((phrase) => normalized.includes(phrase)) ||
      patterns?.some((regex) => regex.test(normalized))
  );

  return match ? match.status : 'Applied';
}

/**
 * Extracts a company name from an email's sender and subject lines using a
 * prioritized fallback chain: subject lines -> sender display name -> email domain.
 */
function extractCompany(sender?: string | null, subject?: string | null): string {
  const normalizedSender = normalizeWhitespace(sender);
  const normalizedSubject = normalizeWhitespace(subject);

  const company =
    extractCompanyFromSubject(normalizedSubject) ||
    extractCompanyFromDisplayName(normalizedSender) ||
    extractCompanyFromDomain(normalizedSender);

  return company ? resolveKnownCompany(company) : '';
}

/**
 * Attempts to extract a non-role company name from subject patterns.
 */
function extractCompanyFromSubject(subject: string): string | null {
  if (!subject) return null;

  for (const pattern of REGEX.company.subjectPatterns) {
    const candidate = subject.match(pattern)?.[1]?.trim();
    if (candidate && !isRoleLike(candidate) && !REGEX.company.nonCompanyPhrases.test(candidate)) {
      return candidate;
    }
  }

  return null;
}

/**
 * Extracts and cleans a company name from the sender's display name.
 */
function extractCompanyFromDisplayName(sender: string): string | null {
  const rawName = sender.match(REGEX.sender.displayName)?.[1]?.trim();
  if (!rawName) return null;

  const displayName = rawName
    .replace(REGEX.sender.viaAtsSuffix, '')
    .replace(REGEX.sender.hiringTeamSuffix, '')
    .trim();

  const isInvalid =
    !displayName ||
    REGEX.sender.genericDisplayName.test(displayName) ||
    REGEX.sender.hebrewOnly.test(displayName);

  return isInvalid ? null : displayName;
}

/**
 * Extracts and formats a company name from the sender's email domain.
 */
function extractCompanyFromDomain(sender: string): string | null {
  const rawEmail = sender.match(REGEX.sender.angleBracketEmail)?.[1] ?? sender;
  const domainPart = rawEmail.toLowerCase().trim().split('@')[1] ?? '';

  const isGenericDomain = GENERIC_SENDER_DOMAINS.some(
    (domain) => domainPart === domain || domainPart.endsWith(`.${domain}`)
  );
  if (!domainPart || isGenericDomain) {
    return null;
  }

  const comeetSlug = domainPart.match(REGEX.company.comeetSubdomain)?.[1];
  if (comeetSlug) {
    return formatCompanySlug(comeetSlug);
  }

  const domainWithoutSuffix = domainPart.replace(REGEX.company.publicSuffix, '');
  const domainTokens = domainWithoutSuffix
    .split('.')
    .filter((token) => token && !IGNORED_DOMAIN_TOKENS.has(token));

  return domainTokens.length > 0 ? formatCompanySlug(domainTokens[domainTokens.length - 1]) : null;
}

/**
 * Resolves a known company alias to its canonical display name if present.
 */
function resolveKnownCompany(name: string): string {
  return KNOWN_COMPANIES.get(name.toLowerCase()) ?? name;
}

/**
 * Checks whether a given string resembles a job role or position title.
 */
function isRoleLike(value: string): boolean {
  if (!value) return false;

  const { titleKeywords, genericTerms } = REGEX.role;
  return titleKeywords.test(value) || genericTerms.test(value);
}

/**
 * Formats a company slug into a clean display name, checking known overrides first.
 */
function formatCompanySlug(slug: string): string {
  const knownCompany = KNOWN_COMPANIES.get(slug.toLowerCase());
  if (knownCompany) {
    return knownCompany;
  }

  return slug
    .split(REGEX.company.slugSeparators)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
    .join(' ');
}

/**
 * Collapses whitespace runs and trims leading/trailing spaces.
 */
function normalizeWhitespace(value?: string | null): string {
  if (!value) return '';
  
  return value.replace(REGEX.normalize.whitespaceRun, ' ').trim();
}
