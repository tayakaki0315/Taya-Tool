import assert from "node:assert/strict";
import test from "node:test";
import { buildEmailTemplate, chooseEmailClipboardText, emailClipboardNodeToText, parseEmailTemplate, safeEmailUrl } from "../lib/email-template.ts";

function profile(id, name, intro = "This expert leads clinical research.") {
  return `#${id} - ${name} - Current Director | 診療部長 at Example Hospital (04/2023 - Present)\n\n${intro}\n\nEmployment History:\nApr 2023 - Present\nExample Hospital - Director\n\nAvailability:\nTime Zone: (GMT+09:00)\nMonday 16 November 10:00 AM - 11:00 AM\n\nHourly Fee: USD1270.00`;
}

test("email generation keeps full angle, source title/dates and intro, excluding the rest of the profile", () => {
  const title = "B. Payers, market access and procurement (Japan c.3)";
  const raw = `Hi Client,\n\nA. Users (Japan c.10):\n${profile("4.1", "First Person")}\n${profile("4.2", "Second Person", "Two paragraphs.\n\nMore source detail.")}\n\n${title}:\n${profile("5.1", "Third Person")}`;
  const groups = parseEmailTemplate(raw);
  assert.deepEqual(groups.map(group => group.label), ["A. Users (Japan c.10)", title]);
  assert.deepEqual(groups.map(group => group.experts.map(expert => expert.number)), [["#4.1", "#4.2"], ["#5.1"]]);
  assert.equal(groups[0].experts[1].introduction, "Two paragraphs.\n\nMore source detail.");
  const html = buildEmailTemplate(groups);
  assert.match(html, /Current Director \| 診療部長 at Example Hospital \(04\/2023 - Present\)/);
  assert.doesNotMatch(html, /Employment History|Hourly Fee|GMT|Hi Client|✅/);
  assert.doesNotMatch(html, /href=/);
});

test("Markdown bookings keep real URLs beside the right expert and do not enter the introduction", () => {
  const url = "https://scheduler.thirdbridge.com/client/example/specialist/one?first=1&second=2";
  const raw = `| **Users**: |\n| --- |\n- **#4.1 - First Person - Current Doctor at Example Hospital (04/2023 - Present)**\n| [Book Now](${url}) | This expert leads clinical research.<br> |\n| --- | --- |\n\n- **#4.2 - Second Person - Former Doctor at Another Hospital (01/2020 - 12/2024)**\n\nThis expert has a different background.`;
  const [group] = parseEmailTemplate(raw);
  assert.equal(group.experts.length, 2);
  assert.equal(group.experts[0].bookingUrl, url);
  assert.equal(group.experts[1].bookingUrl, "");
  assert.equal(group.experts[0].introduction, "This expert leads clinical research.");
  assert.equal(group.experts[1].introduction, "This expert has a different background.");
  const html = buildEmailTemplate([group]);
  assert.match(html, /first=1&amp;second=2/);
  assert.equal((html.match(/href=/g) || []).length, 1);
  // Booking belongs on the title line. Intro paragraphs remain full-width
  // siblings, so one continuous selection can include the entire introduction.
  assert.match(html, /<strong>[\s\S]*?First Person[\s\S]*?<\/strong><span data-email-book="g0-e0"> <a [\s\S]*?Book Now<\/a><\/span><\/p><div data-email-intro="g0-e0"/);
  assert.doesNotMatch(html, /<table|<td/);
});

test("rich clipboard retains booking URLs and cannot replace input with fewer experts or missing intro text", () => {
  const plain = `Users:\n${profile("4.1", "First Person")}\n${profile("4.2", "Second Person")}`;
  const rich = plain.replace("This expert leads clinical research.", "Book Now <https://example.com/book/first>\nThis expert leads clinical research.");
  assert.equal(chooseEmailClipboardText(plain, rich), rich);
  assert.equal(chooseEmailClipboardText(plain, `Users:\n${profile("4.1", "First Person")}`), plain);
  assert.equal(chooseEmailClipboardText(plain, rich.replace("This expert leads clinical research.", "Shortened.")), plain);
});

test("clipboard HTML walker extracts real booking links without scripts and generated HTML escapes source markup", () => {
  const text = value => ({ nodeType: 3, nodeName: "#text", textContent: value, childNodes: [] });
  const node = (tag, children, attributes = {}) => ({ nodeType: 1, nodeName: tag, textContent: null, childNodes: children, getAttribute: name => attributes[name] || null });
  const tree = node("BODY", [node("A", [text("Book Now")], { href: "https://example.com/book" }), node("P", [text(profile("4.1", "First Person"))]), node("SCRIPT", [text("doBadThings()")])]);
  const flattened = emailClipboardNodeToText(tree);
  assert.match(flattened, /Book Now <https:\/\/example.com\/book>/);
  assert.doesNotMatch(flattened, /doBadThings/);
  assert.equal(safeEmailUrl("javascript:alert(1)"), "");
  assert.equal(safeEmailUrl("data:text/html,hello"), "");
  const groups = parseEmailTemplate(`Users:\n${profile("4.1", "A & B", '<img src=x onerror="bad()"> Source text.')}`);
  groups[0].experts[0].bookingUrl = "javascript:bad()";
  const html = buildEmailTemplate(groups);
  assert.match(html, /A &amp; B/);
  assert.match(html, /&lt;img/);
  assert.doesNotMatch(html, /<img|href=/);
});

const decemberAvailability = [
  "Tuesday 1 December 11:00 AM - 4:00 PM",
  "Wednesday 2 December 11:00 AM - 4:00 PM",
  "Thursday 3 December 11:00 AM - 1:00 PM, 7:00 PM - 9:00 PM",
  "Friday 4 December 11:00 AM - 4:00 PM",
  "Thursday 17 December 11:00 AM - 2:00 PM",
  "Friday 18 December 11:00 AM - 4:00 PM",
  "Saturday 19 December 11:00 AM - 2:00 PM",
  "Monday 21 December 11:00 AM - 3:00 PM",
  "Tuesday 22 December 11:00 AM - 5:00 PM",
  "Wednesday 23 December 11:00 AM - 4:00 PM",
  "Thursday 24 December 11:00 AM - 2:00 PM",
];

test("availability-only email extracts the source timezone and shows all eleven dates without section labels", () => {
  const raw = `| **#1.1 - Hiroyuki Inoue - [✅](https://fonts.gstatic.com/s/e/notoemoji/17.0/2705/32.png)Former Executive Management officer at Familymart Co Ltd (Subsidiary of Itochu Cop) (02/2021 - 05/2023)**<br> |\n| --- |\n\nA source introduction that must not appear.\nEmployment History:\nFamilymart Co Ltd\n\n| <br>**Availability:**<br><br>**Time Zone: (GMT+09:00) Tokyo** |\n| --- |\n${decemberAvailability.map(value => `- ${value.replace(/(\d{1,2}:\d{2} AM.*)/, "**$1**")}`).join("\n")}\n\nBook Now <https://example.com/book>\nHourly Fee: USD1180.00`;
  const angles = parseEmailTemplate(raw);
  const expert = angles[0].experts[0];
  assert.equal(expert.name, "Hiroyuki Inoue");
  assert.equal(expert.availability.timeZone, "(GMT+09:00) Tokyo");
  assert.deepEqual(expert.availability.entries, decemberAvailability);
  const html = buildEmailTemplate(angles, { mode: "availability" });
  assert.equal((html.match(/<li\b/g) || []).length, 11);
  assert.match(html.replace(/<[^>]+>/g, ""), /#1\.1 - Hiroyuki Inoue - ✅Former Executive Management officer/);
  assert.doesNotMatch(html, /Availability:|Time Zone:|GMT\+09:00|Tokyo/);
  assert.match(html, /Thursday 3 December <strong>11:00 AM - 1:00 PM, 7:00 PM - 9:00 PM<\/strong>/);
  assert.match(html, /Tuesday 1 December/);
  assert.doesNotMatch(html, /Book Now|href=|A source introduction|Employment History|Hourly Fee|Expert List/);
  const shorter = buildEmailTemplate(angles, { mode: "availability", nameOnly: true });
  assert.match(shorter.replace(/<[^>]+>/g, ""), /#1\.1 - Hiroyuki Inoue/);
  assert.doesNotMatch(shorter, /Executive Management|02\/2021|✅/);
});

test("schedules stay with their expert, combine wrapped time rows and never guess missing availability", () => {
  const raw = `A. Users:\n${profile("1.1", "First Person")}\nB. Suppliers:\n#2.1 - Second Person - Former Director at Supplier\nAvailability:\nTime Zone: (GMT-06:00) Chicago\nThursday 3 December\n11:00 AM - 1:00 PM\n7:00 PM - 9:00 PM\n1.5 credits\n\n#2.2 - Third Person - Current Director at Supplier\n\nThis specialist has not yet provided any availability.\nRequest Availability\nHourly Fee: USD1180.00`;
  const angles = parseEmailTemplate(raw);
  assert.equal(angles[0].experts[0].availability.timeZone, "(GMT+09:00)");
  assert.deepEqual(angles[1].experts[0].availability, { timeZone: "(GMT-06:00) Chicago", entries: ["Thursday 3 December 11:00 AM - 1:00 PM, 7:00 PM - 9:00 PM"] });
  assert.deepEqual(angles[1].experts[1].availability, { timeZone: "", entries: [] });
  const html = buildEmailTemplate(angles, { mode: "availability", missingAvailability: "日時は未提供です。" });
  assert.match(html, /A\. Users:/); assert.match(html, /B\. Suppliers:/);
  assert.match(html, /日時は未提供です。/);
  assert.doesNotMatch(html, /1\.5 credits|USD1180|This expert leads/);
});

test("explicit global timezone and 24-hour Japanese dates are retained without conversion", () => {
  const angles = parseEmailTemplate(`Specialist Availability displayed in (GMT+09:00) Tokyo\n\n#1.1 - First Person - Current Manager at Example\nAvailability:\n12月3日（木） 11:00～13:00、19:00～21:00\n\n#1.2 - Second Person - Former Manager at Example\nAvailability:\nTime Zone: (GMT+00:00) London\nThursday 3 December 9:00 AM - 10:00 AM`);
  assert.equal(angles[0].experts[0].availability.timeZone, "(GMT+09:00) Tokyo");
  assert.equal(angles[0].experts[1].availability.timeZone, "(GMT+00:00) London");
  const html = buildEmailTemplate(angles, { mode: "availability" });
  assert.match(html, /12月3日（木） <strong>11:00～13:00、19:00～21:00<\/strong>/);
  assert.match(html, /Thursday 3 December <strong>9:00 AM - 10:00 AM<\/strong>/);
});

test("rich clipboard cannot improve booking links at the cost of dates, a time window or the timezone", () => {
  const plain = `Users:\n${profile("4.1", "First Person")}\nTuesday 17 November 9:00 AM - 10:00 AM`;
  // Use a schedule row inside Availability, before the fee section boundary.
  const source = plain.replace("\nTuesday 17 November 9:00 AM - 10:00 AM", "").replace("\n\nHourly Fee", "\nTuesday 17 November 9:00 AM - 10:00 AM\n\nHourly Fee");
  const rich = source.replace("Hourly Fee", "Book Now <https://example.com/book>\nHourly Fee");
  assert.equal(chooseEmailClipboardText(source, rich), rich);
  assert.equal(chooseEmailClipboardText(source, rich.replace("Tuesday 17 November 9:00 AM - 10:00 AM", "")), source);
  assert.equal(chooseEmailClipboardText(source, rich.replace("10:00 AM - 11:00 AM", "10:00 AM - 10:30 AM")), source);
  assert.equal(chooseEmailClipboardText(source, rich.replace("GMT+09:00", "GMT+00:00")), source);
});
