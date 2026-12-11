export type NaviMode = "PAST" | "CURRENT";
export type NaviSearchBatch = { companies: string[]; url: string };
export const NAVI_SPLIT_REGEX = /[\r\n,，、。:：/\\;；Ø|◊]+/g;
export const NAVI_MAX_COMPANIES = 10;
export const NAVI_MAX_URL_LENGTH = 3500;

export function naviUniq(values: string[]) {
  return [...new Set(values.map((value) => value.trim()).filter(Boolean))];
}

function encodeValue(value: string) {
  // Encode parentheses and apostrophes as data, not Sales Navigator query syntax.
  return encodeURIComponent(value).replace(/[!'()*]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`).replace(/%/g, "%25");
}

export function formatNaviKeywordGroup(value: string) {
  return naviUniq(value.split(NAVI_SPLIT_REGEX)).map((keyword) => /\p{Script=Han}/u.test(keyword) ? `“${keyword}”` : `"${keyword}"`).join(" OR ");
}

export function buildNaviURL(names: string[], mode: NaviMode, keywords: string) {
  const values = (type: "INCLUDED" | "EXCLUDED") => names.map((name) => `(text%3A${encodeValue(name)}%2CselectionType%3A${type})`).join("%2C");
  const parts = ["spellCorrectionEnabled%3Atrue", "recentSearchParam%3A(doLogHistory%3Atrue)"];
  if (names.length) {
    const filters = mode === "PAST"
      ? `(type%3APAST_COMPANY%2Cvalues%3AList(${values("INCLUDED")}))%2C(type%3ACURRENT_COMPANY%2Cvalues%3AList(${values("EXCLUDED")}))`
      : `(type%3ACURRENT_COMPANY%2Cvalues%3AList(${values("INCLUDED")}))`;
    parts.push(`filters%3AList(${filters})`);
  }
  if (keywords) parts.push(`keywords%3A${encodeValue(keywords)}`);
  return `https://www.linkedin.com/sales/search/people?query=(${parts.join("%2C")})&viewAllFilters=true`;
}

export function buildNaviBatches(companies: string[], mode: NaviMode, keywords: string): NaviSearchBatch[] {
  const names = naviUniq(companies);
  if (!names.length && !keywords) return [];
  const batches: NaviSearchBatch[] = [];
  let current: string[] = [];
  for (const name of names) {
    const candidate = [...current, name];
    if (current.length && (candidate.length > NAVI_MAX_COMPANIES || buildNaviURL(candidate, mode, keywords).length > NAVI_MAX_URL_LENGTH)) {
      batches.push({ companies: current, url: buildNaviURL(current, mode, keywords) });
      current = [];
    }
    current.push(name);
    if (buildNaviURL(current, mode, keywords).length > NAVI_MAX_URL_LENGTH) throw new Error("SEARCH_TERM_TOO_LONG");
  }
  const url = buildNaviURL(current, mode, keywords);
  if (url.length > NAVI_MAX_URL_LENGTH) throw new Error("SEARCH_TERM_TOO_LONG");
  batches.push({ companies: current, url });
  return batches;
}
