import { cleanText, normalizeProfileInput, parseExpert, WEEKDAYS } from "./expert-parser.ts";
import { splitGroupedExpertInput } from "./sheet-groups.ts";

export type EmailExpert = {
  key: string;
  number: string;
  name: string;
  headline: string;
  introduction: string;
  bookingUrl: string;
  availability: { timeZone: string; entries: string[] };
};
export type EmailAngle = { label: string; untitled?: boolean; experts: EmailExpert[] };
export type EmailTemplateMode = "introduction" | "availability";
export type EmailTemplateOptions = { mode?: EmailTemplateMode; nameOnly?: boolean; missingAvailability?: string };

export function safeEmailUrl(value: string) {
  try {
    const url = new URL(value.trim());
    return ["http:", "https:"].includes(url.protocol) ? url.href : "";
  } catch { return ""; }
}

export function escapeEmailHtml(value: string) {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

// Protect booking URLs before the shared Markdown normalizer removes link syntax.
function retainBookingUrls(raw: string) {
  return raw.replace(/\[(Book\s+Now|Request\s+Availability)\]\((https?:\/\/[^\s)]+)\)/gi, "$1 <$2>");
}

const EMAIL_TIME = /\b(?:\d{1,2}[:：]\d{2}(?:\s*[AP]\.?M\.?)?|\d{1,2}\s*[AP]\.?M\.?)/i;

// Keep source dates and timezone labels verbatim. This is extraction only:
// no sorting, year guessing, expired-date filtering or timezone conversion.
function readEmailAvailability(text: string, globalTimeZone: string) {
  const marker = /(?:^|\n)[ \t]*(?:Availability\s*[:：]|(?=Time\s*Zone\s*[:：]))/i.exec(text);
  const firstDate = new RegExp(`(?:^|\\n)[ \\t]*(?:[-•][ \\t]*)?(?:${WEEKDAYS})\\s+\\d`, "i").exec(text);
  let section = marker ? text.slice(marker.index + marker[0].length) : firstDate ? text.slice(firstDate.index) : "";
  section = section.split(/(?:^|\n)[ \t]*(?:Book\s+Now|Request\s+Availability|Employment History\s*[:：]|Hourly Fee\s*[:：]|(?:Fee|Rate|Credits?)\s*[:：]|\d+(?:\.\d+)?\s*(?:credits?|[x×])(?:\s|$)|(?:(?:NB|Note)\s*:\s*)?(?:Please note that\s+)?this\s+(?:specialist|expert)\s+(?:(?:would|will)\s+be\s+(?:charged|billed)|is\s+based\s+in)\b|\[?(?:Screened|Screening|Previous Comments|Comments|Past Experience)\b)/i)[0]
    .replace(/^[ \t]*[-*•][ \t]+/gm, "")
    .replace(new RegExp(`\\s+(?=(?:${WEEKDAYS})\\s+\\d)`, "gi"), "\n");
  let timeZone = "";
  const entries: string[] = [];
  for (const raw of section.split("\n")) {
    const line = raw.trim().replace(/^[-*•][ \t]+/, "");
    if (!line || /^(?:Availability\s*[:：]?|This\s+(?:specialist|expert)\s+has\s+not(?:\s+yet)?\s+provided\s+(?:any\s+)?availability\.?)$/i.test(line)) continue;
    const zone = line.match(/^Time\s*Zone\s*[:：]\s*(.+)$/i);
    if (zone) { timeZone = zone[1]; continue; }
    const firstTime = EMAIL_TIME.exec(line);
    if (entries.length && firstTime?.index === 0) entries[entries.length - 1] += `${EMAIL_TIME.test(entries[entries.length - 1]) ? ", " : " "}${line}`;
    else entries.push(line);
  }
  return { timeZone: timeZone || (entries.length ? globalTimeZone : ""), entries };
}

export function parseEmailTemplate(raw: string): EmailAngle[] {
  const globalTimeZone = normalizeProfileInput(raw).match(/(?:^|\n)Specialist Availability displayed in\s*([^\n]+)/i)?.[1]?.trim() || "";
  return splitGroupedExpertInput(retainBookingUrls(raw)).map((group, groupIndex) => ({
    label: group.label,
    untitled: group.untitled,
    experts: group.blocks.flatMap((block, index) => {
      const text = normalizeProfileInput(block);
      const booking = text.match(/(?:Book\s+Now|Request\s+Availability)[ \t]*(?:[:：][ \t]*)?[<(\[]?(https?:\/\/[^\s<>()[\]]+)/i);
      const schedulerUrl = text.match(/https?:\/\/[^\s<>()[\]]*\/specialist\/[^\s<>()[\]]+/i);
      const bookingUrl = safeEmailUrl(booking?.[1] || schedulerUrl?.[0] || "");
      const withoutBooking = text
        .replace(/(?:Book\s+Now|Request\s+Availability)[ \t]*(?:[:：][ \t]*)?[<(\[]https?:\/\/[^\s<>()[\]]+[>)\]]/gi, "")
        .replace(/^[ \t]*(?:Book\s+Now|Request\s+Availability)[ \t]*(?=\n|$)/gim, "");
      const record = parseExpert(withoutBooking, index, { preserveTitleStatus: true });
      if (!record) return [];
      const introduction = record.introduction.split(/(?:^|\n)This\s+(?:specialist|expert)\s+is\s+based\s+in\b/i)[0].trim();
      return [{ key: `g${groupIndex}-e${index}`, number: record.number, name: record.name,
        headline: withoutBooking.split("\n")[0].trim(), introduction, bookingUrl, availability: readEmailAvailability(withoutBooking, globalTimeZone) }];
    }),
  })).filter((angle) => angle.experts.length);
}

export function buildEmailTemplate(angles: EmailAngle[], options: EmailTemplateOptions = {}) {
  if (options.mode === "availability") {
    return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:1.55;color:#000000;background-color:#ffffff;">${angles.map((angle) => {
      const heading = angle.untitled ? "" : `<p style="font-weight:bold;text-decoration:underline;margin:20px 0 12px;"><strong>${escapeEmailHtml(angle.label)}:</strong></p>`;
      return heading + angle.experts.map((expert) => {
        const headline = options.nameOnly ? `${expert.number} - ${expert.name}` : expert.headline;
        const { entries } = expert.availability;
        const list = entries.length ? `<ul style="margin:8px 0 0;padding-left:24px;list-style-type:disc;list-style-position:outside;">${entries.map((entry) => {
          const firstTime = EMAIL_TIME.exec(entry);
          const date = firstTime ? entry.slice(0, firstTime.index).trimEnd() : entry;
          const time = firstTime ? ` <strong>${escapeEmailHtml(entry.slice(firstTime.index))}</strong>` : "";
          return `<li style="margin:0 0 4px;">${escapeEmailHtml(date)}${time}</li>`;
        }).join("")}</ul>` : `<p style="margin:8px 0 0;">${escapeEmailHtml(options.missingAvailability || "Availability not provided.")}</p>`;
        const title = escapeEmailHtml(headline).replace(/^#[^\s]+/, (number) => `<span style="color:#3d85a8;">${number}</span>`);
        return `<div style="margin:0 0 24px;border:1px solid #d0d6e2;"><p style="font-weight:bold;margin:0;padding:12px 16px;background-color:#f3f6fa;"><strong>${title}</strong></p><div style="padding:14px 16px;">${list}</div></div>`;
      }).join("");
    }).join("")}</div>`;
  }
  const paragraphs = (value: string) => value.split(/\n{2,}/).filter(Boolean)
    .map((part) => `<p style="margin:0 0 8px;line-height:1.55;">${escapeEmailHtml(part).replace(/\n/g, "<br>")}</p>`).join("");
  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.55;color:#000000;background-color:#ffffff;">${angles.map((angle) =>
    `<p style="font-size:13px;font-weight:bold;text-decoration:underline;margin:20px 0 2px;color:#000000;"><strong>${escapeEmailHtml(angle.label)}:</strong></p>${angle.experts.map((expert) => {
      const url = safeEmailUrl(expert.bookingUrl);
      const link = url ? ` <a href="${escapeEmailHtml(url)}" style="color:#3d85a8;text-decoration:underline;">Book Now</a>` : "";
      const headline = escapeEmailHtml(expert.headline).replace(/^#[^\s]+/, (number) => `<span style="color:#3d85a8;">${number}</span>`);
      return `<p style="font-size:13px;margin:0 0 20px;padding-left:26px;color:#000000;"><span aria-hidden="true">•&nbsp;&nbsp;</span><strong>${headline}</strong><span data-email-book="${expert.key}">${link}</span></p>${expert.introduction ? `<div data-email-intro="${expert.key}" style="margin:0 0 20px;">${paragraphs(expert.introduction)}</div>` : ""}`;
    }).join("")}`
  ).join("")}</div>`;
}

type ClipboardNode = {
  nodeType: number; nodeName: string; textContent: string | null; childNodes: Iterable<ClipboardNode>;
  getAttribute?: (name: string) => string | null;
};
const BLOCKS = new Set(["P", "DIV", "TABLE", "THEAD", "TBODY", "TR", "TD", "TH", "LI", "UL", "OL", "H1", "H2", "H3", "H4", "H5", "H6", "SECTION", "ARTICLE"]);

export function emailClipboardNodeToText(node: ClipboardNode): string {
  if (node.nodeType === 3) return node.textContent || "";
  const tag = node.nodeName.toUpperCase();
  if (["SCRIPT", "STYLE", "NOSCRIPT", "HEAD", "IFRAME", "OBJECT"].includes(tag)) return "";
  if (tag === "BR") return "\n";
  const content = [...node.childNodes].map(emailClipboardNodeToText).join("");
  if (tag === "A" && /^(?:Book\s+Now|Request\s+Availability)$/i.test(content.trim())) {
    const url = safeEmailUrl(node.getAttribute?.("href") || "");
    if (url) return `\n${content.trim()} <${url}>\n`;
  }
  return BLOCKS.has(tag) ? `\n${content}\n` : content;
}

export function chooseEmailClipboardText(plain: string, rich: string) {
  const basic = parseEmailTemplate(plain).flatMap((angle) => angle.experts);
  const formattedAngles = parseEmailTemplate(rich);
  const formatted = formattedAngles.flatMap((angle) => angle.experts);
  const available = new Map<string, EmailExpert[]>();
  for (const expert of formatted) {
    const key = `${expert.number}::${expert.name.toLowerCase()}`;
    available.set(key, [...(available.get(key) || []), expert]);
  }
  const compact = (value: string) => value.replace(/\s/g, "");
  const preserved = basic.every((expert) => {
    const candidate = available.get(`${expert.number}::${expert.name.toLowerCase()}`)?.shift();
    return candidate && (!expert.introduction || compact(candidate.introduction).includes(compact(expert.introduction)))
      && (!expert.availability.timeZone || compact(candidate.availability.timeZone) === compact(expert.availability.timeZone))
      && expert.availability.entries.every((entry) => candidate.availability.entries.some((value) => compact(value).includes(compact(entry))));
  });
  const improvesLinks = formatted.filter((expert) => expert.bookingUrl).length > basic.filter((expert) => expert.bookingUrl).length;
  const improvesAngles = formattedAngles.filter((angle) => angle.label !== "Expert List").length > parseEmailTemplate(plain).filter((angle) => angle.label !== "Expert List").length;
  const improvesAvailability = formatted.reduce((sum, expert) => sum + expert.availability.entries.length, 0) > basic.reduce((sum, expert) => sum + expert.availability.entries.length, 0);
  return formatted.length && preserved && (!basic.length || improvesLinks || improvesAngles || improvesAvailability) ? cleanText(rich) : plain;
}
