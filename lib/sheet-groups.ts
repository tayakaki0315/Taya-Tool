import { EXPERT_HEADER_SOURCE, normalizeProfileInput } from "./expert-parser.ts";

export type SheetMember = {
  id: string;
  sheetName: string;
  sheetNames?: string[];
};

export const RESERVED_SHEET_NAMES = ["_TAYA_META", "Expert Summary", "Update Summary", "更新サマリー"];
export const UNASSIGNED_SHEET = "Unassigned";

// Angles retain their full title. Excel's tab-name rules apply only at export.
export function allocateAngleName(value: string, used: Set<string>) {
  const base = value.trim().replace(/\s+/g, " ") || "Expert List";
  let name = base;
  let suffix = 2;
  while (used.has(name.toLowerCase())) name = `${base} (${suffix++})`;
  used.add(name.toLowerCase());
  return name;
}

export function normalizeSheetName(value: string) {
  return (value.trim().replace(/[\\/:*?\[\]]+/g, "-").replace(/^'+|'+$/g, "").trim() || "Expert List").slice(0, 31).trim();
}

export function allocateSheetName(value: string, used: Set<string>) {
  const base = normalizeSheetName(value);
  let name = base;
  let suffix = 2;
  while (used.has(name.toLowerCase())) {
    const ending = ` (${suffix++})`;
    name = `${base.slice(0, 31 - ending.length)}${ending}`;
  }
  used.add(name.toLowerCase());
  return name;
}

const TABLE_DIVIDER = /^\s*\|?\s*(?::?-{1,}:?\s*\|?\s*)+$/;
const PROFILE_SECTION_LABEL = /^(?:Employment History|Availability|Time Zone|Hourly Fee|Screening Questions(?:\s*\/\s*Answers)?|Screening Q&A|(?:(?:Previous|Past)\s+)?Comments?|Past Experience|Notes|Introduction|Relevant Experience|Book Now|Request Availability)$/i;

function headingText(line: string, followedByExpert: boolean) {
  if (new RegExp(EXPERT_HEADER_SOURCE).test(line)) return null;
  const unwrapped = line.trim().replace(/^\|\s*|\s*\|$/g, "");
  const formatted = /^#{1,6}\s+/.test(unwrapped) || /^(?:\*\*[^*]+\*\*|__[^_]+__)\s*[:：]?$/.test(unwrapped);
  const clean = unwrapped.replace(/^#{1,6}\s+/, "").replace(/\*\*|__/g, "").trim();
  const text = clean.replace(/[:：]\s*$/, "").trim();
  if (!followedByExpert || !text || text.startsWith("#") || PROFILE_SECTION_LABEL.test(text.replace(/^[\[【(（]\s*|\s*[\]】)）]$/g, ""))) return null;
  const dateHeading = /^\d{1,2}[/-]\d{1,2}(?:[/-]\d{4})?\s*[-–—]\s*\S/.test(text);
  // A colon-ending or formatted table title introduces the following profile group.
  // Dates, company names and angle names all follow the same structural rule.
  return /[:：]$/.test(clean) || formatted || dateHeading ? text : null;
}

export function splitGroupedExpertInput(raw: string) {
  const sections: { label: string; text: string; untitled: boolean }[] = [];
  let label = "Expert List";
  let untitled = true;
  let lines: string[] = [];
  const expertHeader = new RegExp(EXPERT_HEADER_SOURCE);
  function flush() {
    if (lines.some((line) => expertHeader.test(line))) sections.push({ label, text: lines.join("\n"), untitled });
    lines = [];
  }
  const sourceLines = normalizeProfileInput(raw, true).split("\n");
  for (let index = 0; index < sourceLines.length; index++) {
    const line = sourceLines[index];
    let next = index + 1;
    while (next < sourceLines.length && (!sourceLines[next].trim().replace(/\|/g, "").trim() || TABLE_DIVIDER.test(sourceLines[next]))) next++;
    const heading = headingText(line, expertHeader.test(sourceLines[next] || ""));
    if (heading) {
      flush();
      label = heading;
      untitled = false;
    } else if (!TABLE_DIVIDER.test(line) && line.trim().replace(/\|/g, "").trim()) {
      lines.push(line);
    } else if (!line.trim()) {
      lines.push("");
    }
  }
  flush();
  const used = new Set(RESERVED_SHEET_NAMES.map((name) => name.toLowerCase()));
  const names = new Map<string, string>();
  return sections.map((section) => {
    const key = section.label.toLowerCase();
    const name = names.get(key) ?? allocateAngleName(section.label, used);
    names.set(key, name);
    const starts = [...section.text.matchAll(new RegExp(EXPERT_HEADER_SOURCE, "gm"))];
    return {
      label: section.label,
      name,
      untitled: section.untitled,
      blocks: starts.map((match, index) => section.text.slice(match.index, starts[index + 1]?.index ?? section.text.length).trim()),
    };
  });
}

export function memberSheets(record: SheetMember) {
  return [...new Set(record.sheetNames?.length ? record.sheetNames : [record.sheetName || "Expert List"])];
}

export function applySheetSelection<T extends SheetMember>(
  records: T[],
  target: string,
  selected: string[],
  mode: "move" | "copy",
) {
  const chosen = new Set(selected);
  return records.map((record) => {
    const current = memberSheets(record);
    let names = current;
    if (chosen.has(record.id)) {
      names = mode === "move" && !current.includes(target) ? [target] : [...new Set([...current, target])];
      // The holding sheet does not need to stay as an extra copy.
      if (target !== UNASSIGNED_SHEET) names = names.filter((name) => name !== UNASSIGNED_SHEET);
    } else if (current.includes(target)) {
      names = current.filter((name) => name !== target);
      if (!names.length) names = [UNASSIGNED_SHEET];
    }
    return { ...record, sheetName: names[0], sheetNames: names };
  });
}

export function sheetsAreConfirmed(names: string[], confirmed: string[]) {
  return names.length > 0 && names.every((name) => confirmed.includes(name));
}
