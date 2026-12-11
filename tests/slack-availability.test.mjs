import assert from "node:assert/strict";
import test from "node:test";
import { parseExpert } from "../lib/expert-parser.ts";
import {
  readSlackHeadlinePeriod, slackAvailabilityRows, slackAvailabilityTitle,
  formatSlackAvailabilityCopy, formatSlackAvailabilityCopyHtml,
  formatAllSlackAvailabilityCopies,
} from "../lib/slack-availability.ts";

function expert(headline, schedule, intro = "Source introduction.") {
  const source = `${headline}\n\n${intro}\n\nAvailability:\nTime Zone: (GMT+09:00) Tokyo\n${schedule}\n\nBook Now\nHourly Fee: USD1180.00`;
  return { ...parseExpert(source, 0, { preserveTitleStatus: true }), headlinePeriod: readSlackHeadlinePeriod(source) };
}

test("Slack availability keeps compact source headings and one date/time row with inline code", () => {
  const record = expert("#1.9 - Tsun Yih Wong - [SEA]Former Director & Head, Advanced Ocean Solutions at Ceva Logistics SA (07/2022 - 10/2026)", "Tuesday 8 December 11:00 PM - 11:59 PM\nWednesday 9 December 9:15 AM - 11:00 AM");
  assert.equal(formatSlackAvailabilityCopy(record), "*#1.9 - Tsun Yih Wong - [SEA]Former Director & Head, Advanced Ocean Solutions at Ceva Logistics SA (07/2022 - 10/2026)*\n\n• `Tuesday 8 December`    `11:00 PM - 11:59 PM`\n• `Wednesday 9 December`    `9:15 AM - 11:00 AM`");
  const html = formatSlackAvailabilityCopyHtml(record);
  assert.match(html, /<code[^>]*>Tuesday 8 December<\/code>[^<]*<\/span><code[^>]*>11:00 PM - 11:59 PM<\/code>/);
  assert.doesNotMatch(html, /Availability|Time Zone|GMT|<pre|<em|<blockquote|Source introduction/);
  assert.match(html, /07\/2022 - 10\/2026/);
  assert.equal(slackAvailabilityTitle({ ...record, title: `${record.title} ${record.headlinePeriod}` }), `${record.title} ${record.headlinePeriod}`);
});

test("wrapped dates and time windows keep all original times on the same date row", () => {
  assert.deepEqual(slackAvailabilityRows("Availability:\nTime Zone: (GMT+09:00) Tokyo\n- Tuesday 8 December\n- 10:13 AM - 12:00 PM\n- 9:00 PM - 10:00 PM\n- Friday 1 January 9:00 PM - 10:00 PM\nFriday 1 January 11:00 PM - 11:59 PM"), [
    { date: "Tuesday 8 December", time: "10:13 AM - 12:00 PM, 9:00 PM - 10:00 PM" },
    { date: "Friday 1 January", time: "9:00 PM - 10:00 PM, 11:00 PM - 11:59 PM" },
  ]);
  assert.deepEqual(slackAvailabilityRows("Wednesday, December 9, 2026 09:15 - 11:00\nThursday 10 December 9 AM - 1 PM, 7 PM - 9 PM"), [
    { date: "Wednesday, December 9, 2026", time: "09:15 - 11:00" },
    { date: "Thursday 10 December", time: "9 AM - 1 PM, 7 PM - 9 PM" },
  ]);
});

test("copy all keeps each schedule under its own expert, with no invented status or availability", () => {
  const first = expert("#2.1 - takeshi nakajima - ✅Former Regional General Manager at NIPPON EXPRESS GROUP (05/2017 - 12/2021)", "Tuesday 8 December 10:13 AM - 12:00 PM\nFriday 11 December 9:00 PM - 10:00 PM\nFriday 18 December 9:00 PM - 10:00 PM\nFriday 25 December 9:00 PM - 10:00 PM\nFriday 1 January 9:00 PM - 10:00 PM");
  const second = expert("#2.2 - Ryuichi Honda - Former Corporate Auditor at LOGISTEED, Ltd.", "Tuesday 8 December 11:00 AM - 4:00 PM\nWednesday 9 December 11:00 AM - 7:00 PM\nThursday 10 December 11:00 AM - 4:00 PM");
  const missing = { ...second, name: "No availability", availability: "This specialist has not yet provided any availability.\nRequest Availability" };
  const output = formatAllSlackAvailabilityCopies([first, second, missing]);
  assert.equal((output.plainText.match(/• /g) || []).length, 8);
  assert.equal((output.html.match(/<li\b/g) || []).length, 8);
  assert.equal((output.plainText.match(/✅/g) || []).length, 1);
  assert.ok(output.plainText.indexOf("Friday 1 January") < output.plainText.indexOf("Ryuichi Honda"));
  assert.doesNotMatch(output.plainText, /No availability|────────|```|Time Zone|Availability/);
  assert.deepEqual(formatAllSlackAvailabilityCopies([missing]), { plainText: "", html: '<div style="font-style:normal;"></div>' });
});

test("rich copy safely escapes source text and only includes the introduction when selected", () => {
  const record = expert("#4.1 - A & B - Current Director at Example (04/2023 - Present)", "Tuesday 8 December 9:00 AM - 10:00 AM", '<img src=x onerror="bad()">\nOriginal paragraph.');
  const html = formatSlackAvailabilityCopyHtml(record, true);
  assert.match(html, /A &amp; B/);
  assert.match(html, /&lt;img/);
  assert.match(html, /<br>Original paragraph/);
  assert.doesNotMatch(html, /<img|<script/);
  assert.ok(formatSlackAvailabilityCopy(record, true).includes(record.introduction));
  assert.doesNotMatch(formatSlackAvailabilityCopy(record), /Original paragraph/);
  assert.equal(readSlackHeadlinePeriod("| **#1.1 - Example - Director at Example (04/2023 - Present)** |\n| --- |"), "(04/2023 - Present)");
});
