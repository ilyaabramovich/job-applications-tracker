/**
 * Extracts a job role title from an email's subject and body text using a
 * prioritized set of extraction rules.
 *
 * @param {string | null | undefined} [subject=''] - The raw email subject line.
 * @param {string | null | undefined} [bodyText=''] - The plain-text email body.
 * @returns {string} The cleaned job role title, or an empty string if none matched.
 */
function extractRole(subject, bodyText) {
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
 *
 * @param {string} text - Normalized subject or body text.
 * @param {RoleExtractionRule} rule - The rule definition to apply.
 * @returns {string | null} The validated and cleaned role title, or null if unmatched.
 */
function matchRoleRule(text, rule) {
  if (!text) return null;

  if (rule.useFullMatch) {
    return rule.pattern.test(text) ? text : null;
  }

  const rawMatch = text.match(rule.pattern)?.[1];
  if (!rawMatch) return null;

  const candidate = rawMatch.trim().replace(REGEX.normalize.edgePunctuation, '').trim();
  const maxLength = rule.maxLength ?? Infinity;

  if (!candidate || candidate.length > maxLength || !REGEX.role.titleKeywords.test(candidate)) {
    return null;
  }

  return rule.transform ? rule.transform(candidate) : candidate;
}

/**
 * Detects the current job application status from email or message text.
 *
 * @param {string | null | undefined} [text=''] - The raw text to analyze.
 * @returns {ApplicationStatus} The matched status, defaulting to 'Applied'.
 */
function detectStatus(text) {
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
 *
 * @param {string | null | undefined} sender - The raw email sender header (e.g., "Jane via Greenhouse <no-reply@greenhouse.io>").
 * @param {string | null | undefined} subject - The email subject line.
 * @returns {string} The extracted company name, or the trimmed sender string as a fallback.
 */
function extractCompany(sender, subject) {
  const safeSender = normalizeWhitespace(sender);
  const safeSubject = normalizeWhitespace(subject);

  return (
    extractCompanyFromSubject(safeSubject) ||
    extractCompanyFromDisplayName(safeSender) ||
    extractCompanyFromDomain(safeSender) ||
    safeSender
  );
}

/**
 * Attempts to extract a non-role company name from subject patterns.
 *
 * @param {string} cleanSubject - Normalized, trimmed subject line.
 * @returns {string | null} The matched company name, or null if none found.
 */
function extractCompanyFromSubject(cleanSubject) {
  if (!cleanSubject) return null;

  const subjectPatterns = [
    ...REGEX.company.subjectPrepositions,
    REGEX.company.subjectApplicationFor,
  ];

  for (const pattern of subjectPatterns) {
    const candidate = cleanSubject.match(pattern)?.[1]?.trim();
    if (candidate && !isRoleLike(candidate)) {
      return candidate;
    }
  }

  return null;
}

/**
 * Extracts and cleans a company name from the sender's display name.
 *
 * @param {string} sender - The raw sender header.
 * @returns {string | null} The cleaned display name, or null if generic/invalid.
 */
function extractCompanyFromDisplayName(sender) {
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
 *
 * @param {string} sender - The raw sender header.
 * @returns {string | null} The formatted company name, or null if domain is generic/unusable.
 */
function extractCompanyFromDomain(sender) {
  const rawEmail = sender.match(REGEX.sender.angleBracketEmail)?.[1] ?? sender;
  const domainPart = rawEmail.toLowerCase().trim().split('@')[1] ?? '';

  if (!domainPart || GENERIC_AT_DOMAINS.some((domain) => domainPart.includes(domain))) {
    return null;
  }

  const comeetSlug = domainPart.match(REGEX.company.comeetSubdomain)?.[1];
  if (comeetSlug) {
    return formatSlug(comeetSlug);
  }

  const domainTokens = domainPart
    .split('.')
    .filter((token) => !IGNORED_DOMAIN_TOKENS.has(token));

  return domainTokens.length > 0 ? formatSlug(domainTokens.at(-1)) : null;
}

/**
 * Checks whether a given string resembles a job role or position title.
 *
 * @param {string | null | undefined} value - The candidate text to test.
 * @returns {boolean} True if the value matches role title keywords or generic role terms.
 */
function isRoleLike(value) {
  const normalized = (value ?? '').trim();
  if (!normalized) return false;

  const { titleKeywords, genericTerms } = REGEX.role;
  return titleKeywords.test(normalized) || genericTerms.test(normalized);
}

/**
 * Formats a company slug into a clean display name, checking known overrides first.
 *
 * @param {string | null | undefined} [slug=''] - The raw company slug (e.g., "openai", "jane-street").
 * @returns {string} The formatted company name.
 */
function formatSlug(slug) {
  const trimmed = (slug ?? '').trim();
  if (!trimmed) return '';

  const lower = trimmed.toLowerCase();
  if (KNOWN_COMPANIES.has(lower)) {
    return KNOWN_COMPANIES.get(lower);
  }

  return trimmed
    .split(/[-_\s]+/)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
    .join(' ');
}