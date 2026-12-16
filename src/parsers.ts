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

  let rawCandidate: string | undefined;
  if (rule.useFullMatch) {
    if (!rule.pattern.test(text)) return null;
    rawCandidate = text;
  } else {
    rawCandidate = text.match(rule.pattern)?.[1];
  }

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