export type ExpertRecord = {
  id: string;
  stableId: string;
  number: string;
  name: string;
  company: string;
  title: string;
  relevantExperience: string;
  employmentHistory: string;
  introduction: string;
  screening: string;
  fee: string;
  availability: string;
  sheetName: string;
  sheetNames?: string[];
  warnings: string[];
};

export const MONTHS =
  "Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec|January|February|March|April|June|July|August|September|October|November|December";
export const WEEKDAYS =
  "Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday";
// The identifier may be a number, a screening marker, a symbol, or empty.
export const EXPERT_HEADER_SOURCE = String.raw`^[ \t]*#(\S*)[ \t]+[-–—][ \t]+([^\r\n]+?)[ \t]+[-–—][ \t]+`;

export function cleanText(value: string) {
  return value
    .replace(/\r\n?|[\u2028\u2029]/g, "\n")
    .replace(/\u00a0/g, " ")
    .replace(/[ \t]+/g, " ")
    .replace(/ *\n */g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

// Pasted profiles may be plain text or Markdown copied from the profile tables.
// Retain group-heading emphasis until sheet names have been detected.
export function normalizeProfileInput(raw: string, preserveHeadingEmphasis = false) {
  let text = raw.replace(/\r\n?|[\u2028\u2029]/g, "\n")
    .split("\n")
    .map((line) => {
      if (/^\s*\|?\s*(?::?-+:?\s*\|?\s*)+$/.test(line) || /^\s*\\\s*$/.test(line)) return "";
      if (!/^\s*\|.*\|\s*$/.test(line)) return line;
      const row = line.trim().slice(1, -1).trim();
      // A role can itself contain a pipe; keep expert headlines intact.
      return /^(?:\*\*|__)?#\S*[ \t]+[-–—]/.test(row)
        ? row
        : row.replace(/(?<!\\)\|/g, "\t");
    }).join("\n")
    .replace(/<br\s*\/?\s*>/gi, "\n")
    .replace(/\[([^\]\n]*)\]\([^\n)]*\)/g, "$1")
    .replace(/\\\|/g, "|")
    .replace(/^[ \t]*\*([^*\n]+)\*[ \t]*$/gm, "$1")
    .replace(/&nbsp;|&#160;/gi, " ")
    .replace(/&amp;/gi, "&");
  text = text.replace(/^[ \t]*[-+*•][ \t]+(?=(?:\*\*|__)?#\S*[ \t]+[-–—])/gm, "");
  text = preserveHeadingEmphasis
    ? text.replace(/^[ \t]*(?:\*\*|__)(?=#\S*[ \t]+[-–—])/gm, "")
    : text.replace(/\*\*|__/g, "");
  return cleanText(text);
}

export function removeAvailabilityPlaceholder(value: string) {
  return cleanText(
    value.replace(
      /(?:This\s+(?:specialist|expert)\s+has\s+not(?:\s+yet)?\s+provided\s+(?:any\s+)?availability\.?|Request\s+Availability)/gi,
      "",
    ),
  );
}

export function createStableId() {
  if (typeof crypto !== "undefined" && "randomUUID" in crypto) {
    return crypto.randomUUID();
  }
  return `taya-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

export function comparableText(value: string) {
  return cleanText(value).toLocaleLowerCase();
}

export function personKey(value: string) {
  return value
    .toLocaleLowerCase()
    .normalize("NFKC")
    .replace(/[^a-z0-9\p{L}]+/gu, "")
    .trim();
}

export function excelCellText(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return cleanText(String(value));
  }
  if (typeof value === "object") {
    const objectValue = value as {
      richText?: Array<{ text?: string }>;
      result?: unknown;
      text?: unknown;
      hyperlink?: unknown;
    };
    if (Array.isArray(objectValue.richText)) {
      return cleanText(objectValue.richText.map((part) => part.text ?? "").join(""));
    }
    if (objectValue.result !== undefined) return excelCellText(objectValue.result);
    if (objectValue.text !== undefined) return excelCellText(objectValue.text);
  }
  return cleanText(String(value));
}

export function splitExpertBlocks(raw: string) {
  const text = normalizeProfileInput(raw);
  const regex = new RegExp(EXPERT_HEADER_SOURCE.replace(/^\^/, ""), "g");
  const starts: number[] = [];
  let match: RegExpExecArray | null;

  while ((match = regex.exec(text)) !== null) starts.push(match.index);
  return starts.map((start, index) =>
    text.slice(start, starts[index + 1] ?? text.length).trim(),
  );
}

type ScreeningBoundary = {
  markerIndex: number;
  contentStart: number;
};

type ScreeningMarker = {
  type: "question" | "answer";
  markerIndex: number;
  contentStart: number;
};

const SCREENING_MARKER_SOURCE = String.raw`(?:[\[【]\s*(?:Q(?:\d+)?\s*[.。:：)\-]?|A(?:\d+)?\s*[.。:：),，;；\-]?|回答\s*[.。:：\-]?|→)\s*[\]】]|[①-⑳❶-❿⓫-⓴]|Q(?:\d+)?\s*[.。:：)\-]|A(?:\d+)?\s*[.。:：),，;；\-]|Q\d+\b|A\d+\b|回答\s*[:：]|→)`;

export function screeningMarkerRegex(global = false) {
  return new RegExp(`(^|\\s)(${SCREENING_MARKER_SOURCE})`, global ? "gimu" : "imu");
}

export function screeningMarkers(source: string) {
  const markers: ScreeningMarker[] = [];
  const regex = screeningMarkerRegex(true);
  let match: RegExpExecArray | null;

  while ((match = regex.exec(source)) !== null) {
    const prefixLength = match[1]?.length ?? 0;
    const marker = match[2];
    const normalized = marker.replace(/[\[\]【】\s.。:：),，;；\-]/g, "");
    markers.push({
      type: /^(?:Q|[①-⑳❶-❿⓫-⓴])/i.test(normalized) ? "question" : "answer",
      markerIndex: match.index + prefixLength,
      contentStart: match.index + match[0].length,
    });
  }
  return markers;
}

export function findRoleDateEnd(source: string) {
  const roleDate = new RegExp(
    `\\((?:\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\s*-\\s*(?:Present|\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\)`,
    "i",
  ).exec(source);
  return roleDate && roleDate.index !== undefined
    ? roleDate.index + roleDate[0].length
    : -1;
}

export function findScreeningBoundary(source: string): ScreeningBoundary | null {
  const candidates: ScreeningBoundary[] = [];
  const labeledPatterns = [
    /[\[【(（][ \t]*(?:(?:previous|past)[ \t]+comments?|comments?|past[ \t]+experience)[ \t]*[\]】)）][ \t]*[:：]?/i,
    /^[ \t]*(?:(?:previous|past)[ \t]+comments?|comments?|past[ \t]+experience)(?:[ \t]*[:：][ \t]*|[ \t]*(?=\n|$))/im,
    /[(（][ \t]*Screen(?:ed|ing)\b[^)）\r\n]*[)）][ \t]*:?/i,
    /Screen(?:ed|ing)\s*-\s*Update(?:\s*\([^)]*\)|\s+\d{1,2}\/\d{1,2}\/\d{2,4})?\s*:?/i,
    /Screening update(?:\s*\([^)]*\)|\s+\d{1,2}\/\d{1,2}\/\d{2,4})?\s*:?/i,
    /[\[【]\s*Screen(?:ed|ing)\b[^\]】]*[\]】]\s*:?/i,
    /\bScreen(?:ed|ing)\s+\d{1,2}\/\d{1,2}(?:\/\d{2,4})?\s*:?/i,
  ];

  labeledPatterns.forEach((pattern) => {
    const match = pattern.exec(source);
    if (match && match.index !== undefined) {
      candidates.push({
        markerIndex: match.index,
        contentStart: match.index + match[0].length,
      });
    }
  });

  const firstQuestion = screeningMarkers(source).find(
    (marker) => marker.type === "question",
  );
  if (firstQuestion) {
    candidates.push({
      markerIndex: firstQuestion.markerIndex,
      contentStart: firstQuestion.markerIndex,
    });
  }

  return candidates.sort((a, b) => a.markerIndex - b.markerIndex)[0] ?? null;
}

export function matchIndex(source: string, regex: RegExp) {
  const match = regex.exec(source);
  return match ? match.index : -1;
}

export function firstPositive(...values: number[]) {
  const available = values.filter((value) => value >= 0);
  return available.length ? Math.min(...available) : -1;
}

export function sectionAfter(
  source: string,
  marker: RegExp,
  endingMarkers: RegExp[],
) {
  const match = marker.exec(source);
  if (!match) return "";
  const start = match.index + match[0].length;
  const tail = source.slice(start);
  const ends = endingMarkers.map((regex) => matchIndex(tail, regex));
  const end = firstPositive(...ends);
  return cleanText(end >= 0 ? tail.slice(0, end) : tail);
}

export function formatEmploymentHistory(source: string) {
  return removeAvailabilityPlaceholder(source).replace(
    new RegExp(`\\s+(?=(?:${MONTHS})\\s+\\d{4}\\s*-\\s*)`, "gi"),
    "\n",
  );
}

export function formatAvailability(source: string) {
  return removeAvailabilityPlaceholder(source)
    .replace(/\s+(?=Time Zone\s*:)/gi, "\n")
    .replace(new RegExp(`\\s+(?=(?:${WEEKDAYS})\\s+)`, "gi"), "\n")
    .trim();
}

export function formatScreening(source: string) {
  return removeAvailabilityPlaceholder(source)
    .replace(/\s+(?=(?:Q|A)(?:\d+)?\s*[).:\-])/gi, "\n")
    .replace(/\n{2,}/g, "\n")
    .trim();
}

export function companyKey(value: string) {
  return value
    .toLowerCase()
    .replace(/&/g, "and")
    .replace(
      /\b(corporation|corp|incorporated|inc|company|co|limited|ltd|llc|plc|gmbh|ag|sa)\b/g,
      "",
    )
    .replace(/[^a-z0-9\p{L}]+/gu, "")
    .trim();
}

export function parseCompany(headline: string) {
  const dated = new RegExp(
    `\\bat\\s+(.+?)\\s*\\((?:\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\s*-\\s*(?:Present|\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\)`,
    "gi",
  );
  const matches = [...headline.matchAll(dated)];
  if (matches.length) return cleanText(matches[matches.length - 1][1]);

  const fallback = headline.match(/\bat\s+(.+?)(?:\s*\(|$)/i);
  return fallback ? cleanText(fallback[1]) : "";
}

export function parseTitle(headline: string, preserveTitleStatus = false) {
  const datedSuffix = new RegExp(
    `\\s*\\((?:\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\s*-\\s*(?:Present|\\d{2}\\/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\)\\s*$`,
    "i",
  );
  const title = preserveTitleStatus
    ? headline
    : headline.replace(/^[\s✅✔☑\uFE0F]+/u, "");
  return cleanText(title.replace(datedSuffix, ""));
}

export function relatedHistory(employmentHistory: string, company: string) {
  if (!employmentHistory || !company) return "";
  const key = companyKey(company);
  if (!key) return "";
  return employmentHistory
    .split(/\n(?=(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec|January|February|March|April|June|July|August|September|October|November|December)\s+\d{4}\s*-)/i)
    .filter((entry) => companyKey(entry).includes(key))
    .join("\n")
    .trim();
}

export function calculateWarnings(record: {
  name: string;
  company: string;
  relevantExperience: string;
  employmentHistory: string;
  introduction: string;
  screening: string;
  fee: string;
  availability: string;
}) {
  const warnings: string[] = [];
  if (!record.name) warnings.push("Name");
  if (!record.company) warnings.push("Company");
  if (!record.introduction) warnings.push("Introduction");
  if (!record.screening) warnings.push("Screening Q&A");
  if (!record.employmentHistory) warnings.push("Employment History");
  if (
    record.company &&
    record.employmentHistory &&
    !record.relevantExperience
  )
    warnings.push("Relevant Experience");
  if (!record.fee) warnings.push("Fee");
  if (!record.availability) warnings.push("Availability");
  return warnings;
}

const FEE_SECTION_MARKER = /\bHourly Fee\s*[:：]|^[ \t]*(?:(?:Fee|Rate|Credits?)\s*[:：][ \t]*(?=\d)|(?:(?:NB|Note)\s*:[ \t]*)?(?:Please note that[ \t]+)?this (?:specialist|expert)[ \t]+(?:would|will)[ \t]+be[ \t]+(?:charged|billed)[ \t]+at\b|\d+(?:\.\d+)?[ \t]*(?:credits?|[x×])[ \t]*$)/im;

export function parseExpertFee(source: string, defaultFeeCredits?: number) {
  const money = source.match(/Hourly Fee\s*[:：]\s*([A-Z]{3}\s*[\d,.]+)/i);
  if (money) return `Hourly Fee: ${money[1].replace(/\s+/g, "")}`;
  const credits = source.match(/\b(\d+(?:\.\d+)?)[ \t]*credits?\b/i);
  const labeledCredits = source.match(/\bcredits?\s*[:：][ \t]*(\d+(?:\.\d+)?)/i);
  const chargedMultiplier = source.match(/\b(?:charged|billed|priced)[ \t]+at[ \t]+(\d+(?:\.\d+)?)[ \t]*[x×](?=\s|[.,;)]|$)/i);
  const labeledMultiplier = source.match(/\b(?:Hourly Fee|Fee|Rate)\s*[:：][ \t]*(\d+(?:\.\d+)?)[ \t]*[x×](?=\s|[.,;)]|$)/i);
  const standaloneMultiplier = source.match(/^[ \t]*(\d+(?:\.\d+)?)[ \t]*[x×][ \t]*$/im);
  const headlineMultiplier = source.split("\n")[0].match(/[ \t]+(\d+(?:\.\d+)?)[ \t]*[x×][ \t]*$/i);
  const explicit = credits || labeledCredits || chargedMultiplier || labeledMultiplier || standaloneMultiplier || headlineMultiplier;
  const value = explicit ? Number(explicit[1]) : /Hourly Fee\s*[:：]/i.test(source) ? undefined : defaultFeeCredits;
  return value !== undefined && Number.isFinite(value) && value > 0
    ? `${value} ${value === 1 ? "credit" : "credits"}`
    : "";
}

type ParseExpertOptions = {
  preserveTitleStatus?: boolean;
  defaultFeeCredits?: number;
};

export function parseExpert(
  block: string,
  index: number,
  options: ParseExpertOptions = {},
): ExpertRecord | null {
  block = normalizeProfileInput(block);
  const header = block.match(new RegExp(EXPERT_HEADER_SOURCE));
  if (!header) return null;

  const number = `#${header[1]}`;
  const name = cleanText(header[2]);
  const body = block.slice(header[0].length).trim();

  const firstLineEnd = body.indexOf("\n");
  const roleDateEnd = findRoleDateEnd(body);
  const fallbackIntroduction = matchIndex(
    body,
    /\b(?:This expert|The expert|This specialist|He has|She has)\b/i,
  );
  const headlineEnd =
    firstLineEnd >= 0
      ? firstLineEnd
      : roleDateEnd >= 0
        ? roleDateEnd
        : fallbackIntroduction;
  const headline = cleanText(
    headlineEnd >= 0 ? body.slice(0, headlineEnd) : body,
  );
  const content = cleanText(
    headlineEnd >= 0 ? body.slice(headlineEnd) : "",
  );
  const screeningBoundary = findScreeningBoundary(content);
  const employmentIndex = matchIndex(content, /Employment History\s*:/i);
  const availabilityIndex = matchIndex(content, /Availability\s*:/i);
  const feeIndex = matchIndex(content, FEE_SECTION_MARKER);
  const profileEnd = firstPositive(
    screeningBoundary?.markerIndex ?? -1,
    employmentIndex,
    availabilityIndex,
    feeIndex,
  );
  const introduction = removeAvailabilityPlaceholder(
    profileEnd >= 0 ? content.slice(0, profileEnd) : content,
  );
  const roleHeadline = headline.replace(/[ \t]+\d+(?:\.\d+)?[ \t]*[x×][ \t]*$/i, "");
  const company = parseCompany(roleHeadline);
  const title = parseTitle(roleHeadline, options.preserveTitleStatus);

  let screening = "";
  if (screeningBoundary) {
    const screeningTail = content.slice(screeningBoundary.contentStart);
    const screeningEnd = firstPositive(
      matchIndex(screeningTail, /Employment History\s*:/i),
      matchIndex(screeningTail, /Availability\s*:/i),
      matchIndex(screeningTail, FEE_SECTION_MARKER),
      matchIndex(screeningTail, /This specialist is based/i),
    );
    screening = formatScreening(
      screeningEnd >= 0
        ? screeningTail.slice(0, screeningEnd)
        : screeningTail,
    );
  }
  const employmentHistory = formatEmploymentHistory(
    sectionAfter(body, /Employment History\s*:/i, [
      /Availability\s*:/i,
      /This\s+(?:specialist|expert)\s+has\s+not(?:\s+yet)?\s+provided\s+(?:any\s+)?availability/i,
      /Request\s+Availability/i,
      /Book Now/i,
      /This specialist is based/i,
      FEE_SECTION_MARKER,
    ]),
  );
  const availability = formatAvailability(
    sectionAfter(body, /Availability\s*:/i, [
      /Book Now/i,
      /This specialist is based/i,
      FEE_SECTION_MARKER,
    ]),
  );
  const fee = parseExpertFee(block, options.defaultFeeCredits);
  const relevantExperience = relatedHistory(employmentHistory, company);

  const warnings = calculateWarnings({
    name,
    company,
    relevantExperience,
    employmentHistory,
    introduction,
    screening,
    fee,
    availability,
  });

  return {
    id: `${number}-${index}-${Date.now()}`,
    stableId: createStableId(),
    number,
    name,
    company,
    title,
    relevantExperience,
    employmentHistory,
    introduction,
    screening,
    fee,
    availability,
    sheetName: "Expert List",
    sheetNames: ["Expert List"],
    warnings,
  };
}

export function parseExperts(raw: string) {
  return splitExpertBlocks(raw)
    .map((block, index) => parseExpert(block, index))
    .filter((record): record is ExpertRecord => Boolean(record));
}

