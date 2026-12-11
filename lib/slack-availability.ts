import { formatAvailability, MONTHS, normalizeProfileInput } from "./expert-parser.ts";

type AvailabilityExpert = {
  number: string;
  name: string;
  title: string;
  introduction: string;
  availability: string;
  headlinePeriod?: string;
};

export type SlackAvailabilityRow = { date: string; time: string };

const ROLE_PERIOD = new RegExp(
  `\\((?:\\d{2}/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\s*[-–—]\\s*(?:Present|\\d{2}/\\d{4}|(?:${MONTHS})\\s+\\d{4})\\)`,
  "i",
);
const TIME = /\b(?:\d{1,2}[:：]\d{2}(?:\s*[AP]\.?M\.?)?|\d{1,2}\s*[AP]\.?M\.?)/i;

// The shared profile title omits the role's date suffix. Keep the actual
// headline dates separately rather than guessing them from employment history.
export function readSlackHeadlinePeriod(block: string) {
  const headline = normalizeProfileInput(block).split("\n")[0];
  return headline.match(ROLE_PERIOD)?.[0] || "";
}

export function slackAvailabilityTitle(record: AvailabilityExpert) {
  return record.headlinePeriod && !ROLE_PERIOD.test(record.title)
    ? `${record.title} ${record.headlinePeriod}`
    : record.title;
}

// Extraction only: preserve source dates, order and unusual minutes; no timezone conversion.
// Wrapped time lines and multiple windows belong to the same date row.
export function slackAvailabilityRows(source: string): SlackAvailabilityRow[] {
  const text = formatAvailability(normalizeProfileInput(source)
    .replace(/^[ \t]*[-+*•][ \t]*/gm, ""));
  const rows: SlackAvailabilityRow[] = [];
  let pendingDate = "";
  for (const raw of text.split("\n")) {
    const line = raw.trim();
    if (!line || /^(?:Availability\s*[:：]?|Time\s*Zone\s*[:：]|Specialist Availability displayed in|Request Availability|Book Now)/i.test(line)) continue;
    const firstTime = TIME.exec(line);
    if (!firstTime) {
      if (/^(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b/i.test(line)) pendingDate = line;
      continue;
    }
    const date = firstTime.index > 0
      ? line.slice(0, firstTime.index).trim().replace(/[:：]$/, "")
      : pendingDate || rows.at(-1)?.date || "";
    const time = line.slice(firstTime.index).trim();
    const existing = rows.find(row => row.date === date);
    if (existing) existing.time += `, ${time}`;
    else rows.push({ date, time });
    pendingDate = "";
  }
  return rows;
}

export function hasSlackAvailability(record: AvailabilityExpert) {
  return slackAvailabilityRows(record.availability).length > 0;
}

function escapeHtml(value: string) {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;")
    .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

export function formatSlackAvailabilityRows(rows: SlackAvailabilityRow[]) {
  return rows.map(({ date, time }) =>
    `• ${date ? `\`${date}\`    ` : ""}\`${time}\``,
  ).join("\n");
}

const CODE_STYLE = "color:#e01e5a;background-color:#f8f8f8;border:1px solid #dedede;border-radius:3px;padding:1px 3px;font-family:Consolas,Menlo,monospace;font-size:0.92em;font-style:normal;";

export function formatSlackAvailabilityRowsHtml(rows: SlackAvailabilityRow[]) {
  return `<ul style="list-style-type:disc;margin:0;padding-left:24px;line-height:1.5;font-style:normal;">${rows.map(({ date, time }) =>
    `<li style="margin:0;font-style:normal;">${date ? `<span style="display:inline-block;min-width:14em;vertical-align:top;"><code style="${CODE_STYLE}">${escapeHtml(date)}</code>&nbsp;&nbsp;</span>` : ""}<code style="${CODE_STYLE}font-weight:700;">${escapeHtml(time)}</code></li>`,
  ).join("")}</ul>`;
}

export function formatSlackAvailabilityCopy(record: AvailabilityExpert, includeIntroduction = false) {
  const rows = slackAvailabilityRows(record.availability);
  if (!rows.length) return "";
  return [
    `*${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}*`,
    includeIntroduction ? record.introduction : "",
    formatSlackAvailabilityRows(rows),
  ].filter(Boolean).join("\n\n");
}

export function formatSlackAvailabilityCopyHtml(record: AvailabilityExpert, includeIntroduction = false) {
  const rows = slackAvailabilityRows(record.availability);
  if (!rows.length) return "";
  const introduction = includeIntroduction && record.introduction
    ? `<p style="margin:0 0 12px;">${escapeHtml(record.introduction).replace(/\n/g, "<br>")}</p>` : "";
  return `<div style="margin:0 0 20px;font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5;font-style:normal;"><p style="margin:0 0 10px;"><strong style="font-style:normal;font-weight:700;"><span style="color:#51869b;">${escapeHtml(record.number)}</span> - ${escapeHtml(record.name)} - ${escapeHtml(slackAvailabilityTitle(record))}</strong></p>${introduction}${formatSlackAvailabilityRowsHtml(rows)}</div>`;
}

export function formatAllSlackAvailabilityCopies(records: AvailabilityExpert[], includeIntroduction = false) {
  const available = records.filter(hasSlackAvailability);
  return {
    plainText: available.map(record => formatSlackAvailabilityCopy(record, includeIntroduction)).join("\n\n\n"),
    html: `<div style="font-style:normal;">${available.map(record => formatSlackAvailabilityCopyHtml(record, includeIntroduction)).join("")}</div>`,
  };
}
