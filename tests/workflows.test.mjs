import assert from "node:assert/strict";
import test from "node:test";
import { splitGroupedExpertInput, applySheetSelection, allocateAngleName, allocateSheetName, memberSheets, sheetsAreConfirmed } from "../lib/sheet-groups.ts";
import { parseExpert, parseExperts } from "../lib/expert-parser.ts";
import { chooseProfileClipboardText, clipboardNodeToText } from "../lib/profile-clipboard.ts";
import { buildNaviBatches, formatNaviKeywordGroup, NAVI_MAX_COMPANIES, NAVI_MAX_URL_LENGTH } from "../lib/navi-search.ts";

function profile(number, name = `Expert ${number}`) {
  return `#${number} - ${name} - 10/11✅ Former Director at Example Co (01/2017 - 02/2024)

This expert worked on technical products.

Q1. Which applications do you know?
A1. Firefighting and protective fabrics.

Employment History:
Jan 2017 - Feb 2024
Example Co - Director

Availability:
Time Zone: (GMT+02:00) Amsterdam
Tuesday 13 October 2:00 PM - 5:00 PM

Hourly Fee: USD1180.00`;
}

const input = `10/9-peng-san:\n\n${["8.2", "9.1", "9.4"].map((id) => profile(id)).join("\n\n")}

| **10/11-Aramid suppliers-peng-san**: |
| ------------------------------------ |

${["15.4", "21.1", "22.3"].map((id) => profile(id)).join("\n\n")}`;

test("recognizes plain and Markdown headings and the six expected memberships", () => {
  const groups = splitGroupedExpertInput(input);
  assert.deepEqual(groups.map((group) => group.name), ["10/9-peng-san", "10/11-Aramid suppliers-peng-san"]);
  let index = 0;
  const members = groups.map((group) => group.blocks.map((block) => parseExpert(block, index++)));
  assert.deepEqual(members.map((records) => records.map((record) => record.number)), [["#8.2", "#9.1", "#9.4"], ["#15.4", "#21.1", "#22.3"]]);
  for (const records of members) for (const record of records) {
    assert.match(record.screening, /Q1\. Which applications do you know\?\nA1\. Firefighting and protective fabrics\./);
    assert.doesNotMatch(record.introduction + record.screening + record.employmentHistory, /peng-san|---/);
  }
});

test("expert headline dates do not create sheets and ungrouped input stays usable", () => {
  const groups = splitGroupedExpertInput(profile("8.2"));
  assert.equal(groups.length, 1);
  assert.equal(groups[0].name, "Expert List");
});

test("company and angle table titles create five groups, including empty identifier profiles", () => {
  const titles = ["Panasonic, Anker, Apple, Toshiba R&D", "Laminate suppliers JP", "Laminate suppliers China", "10/9-peng-san", "10/11-Aramid suppliers-peng-san"];
  const numbers = [
    ["16.13", "20.0", "20.1", "20.3", "20.4", "20.5", "20.6", "20.7", "20.8", "20.9", "20.10"],
    ["=", "scr", "❌", "scr", "", "", "", "", "", "", "16.0", "16.1", "16.2", "16.3", "16.5", "16.6", "16.7", "16.8", "16.9", "16.10", "16.11", "16.12", "16.20"],
    ["", "18.0", "18.1", "18.2", "18.3", "18.4", "18.5", "18.6", "18.7"],
    ["8.2", "9.1", "9.4"],
    ["15.4", "21.1", "22.3"],
  ];
  const raw = titles.map((title, index) => `| ${title}: |\n| ----- |\n|   |\n| - |\n${numbers[index].map((number, person) => profile(number, `Person ${index}-${person}`)).join("\n\n")}`).join("\n\n");
  const groups = splitGroupedExpertInput(raw);
  assert.deepEqual(groups.map((group) => group.label), titles);
  assert.deepEqual(groups.map((group) => group.blocks.length), [11, 23, 9, 3, 3]);
  assert.equal(groups.reduce((sum, group) => sum + group.blocks.length, 0), 49);
  let index = 0;
  const records = groups.flatMap((group) => group.blocks.map((block) => parseExpert(block, index++)));
  assert.equal(records.filter(Boolean).length, 49);
  assert.equal(new Set(records.map((record) => record.id)).size, 49);
  assert.equal(records.filter((record) => record.number === "#").length, 7);
  assert.equal(records.filter((record) => record.number === "#scr").length, 2);
  for (const record of records) assert.doesNotMatch(record.introduction + record.screening + record.employmentHistory, /Laminate suppliers|Panasonic, Anker|peng-san/);
});

test("missing first title remains a separate unnamed group, without inventing a company title", () => {
  const groups = splitGroupedExpertInput(`${profile("1.1")}\n\nLaminate suppliers JP:\n${profile("2.1")}`);
  assert.equal(groups[0].name, "Expert List");
  assert.equal(groups[0].untitled, true);
  assert.equal(groups[1].name, "Laminate suppliers JP");
  assert.equal(groups[1].untitled, false);
});

test("profile section labels remain inside profiles and cannot create new sheet groups", () => {
  const raw = `Suppliers:\n${profile("1.1")}\nComments:\n${profile("2.1")}`;
  assert.equal(splitGroupedExpertInput(raw).length, 1);
  assert.equal(splitGroupedExpertInput(raw)[0].blocks.length, 2);
});

test("blank identifier profiles are not mistaken for Markdown headings", () => {
  const raw = `Suppliers:\n# - First Person - Current Director at Example Co\n# - Second Person - Current Manager at Example Co`;
  const groups = splitGroupedExpertInput(raw);
  assert.equal(groups.length, 1);
  assert.equal(groups[0].blocks.length, 2);
  assert.deepEqual(groups[0].blocks.map((block, index) => parseExpert(block, index).name), ["First Person", "Second Person"]);
  assert.equal(parseExperts(raw).length, 2);
});

test("clipboard table and paragraph boundaries recover group titles without executing markup", () => {
  const text = (value) => ({ nodeType: 3, nodeName: "#text", textContent: value, childNodes: [] });
  const element = (name, ...children) => ({ nodeType: 1, nodeName: name, textContent: null, childNodes: children });
  const tree = element("BODY", element("TABLE", element("TR", element("TD", element("B", text("Laminate suppliers JP:"))))), element("P", text(profile("1.1"))), element("STYLE", text("invisible rules")), element("SCRIPT", text("untrusted script")));
  const flattened = clipboardNodeToText(tree);
  assert.doesNotMatch(flattened, /untrusted script|invisible rules/);
  const result = chooseProfileClipboardText(profile("1.1"), flattened);
  assert.equal(splitGroupedExpertInput(result)[0].name, "Laminate suppliers JP");
});

test("rich clipboard fallback must not lose experts or replace good plain text", () => {
  const plain = `${profile("1.1")}\n${profile("2.1")}`;
  assert.equal(chooseProfileClipboardText(plain, `Suppliers:\n${profile("1.1")}`), plain);
  const alreadyGrouped = `Suppliers:\n${profile("1.1")}`;
  assert.equal(chooseProfileClipboardText(alreadyGrouped, alreadyGrouped), alreadyGrouped);
});

test("repeated full angle headings reuse a group and distinct titles retain their original characters", () => {
  const groups = splitGroupedExpertInput(`10/9-peng-san:\n${profile("1.1")}\n10/9-peng-san:\n${profile("1.2")}\n10-9-peng-san:\n${profile("1.3")}`);
  assert.deepEqual(groups.map((group) => group.name), ["10/9-peng-san", "10/9-peng-san", "10-9-peng-san"]);
});

test("long angle names retain their ending and bulleted Markdown profiles stay in four distinct groups", () => {
  const labels = ["自社で紡糸(BCF押出)をしているカーペットメーカーの、購買・技術・品質の担当者", "北米で繊維向けの原液着色剤を販売している会社の、営業・技術の元担当者", "10/27 ① 自動車（外装加飾フィルム）", "Inkjet Printing Market – Ink & Pigment Dispersion Supplier Selection"];
  const ids = ["1.2", "2.4", "4.1", "5.1"];
  const raw = labels.map((label, index) => `| **${label}**: |\n| --- |\n| |\n| - |\n- **#${ids[index]} - Expert ${index} - Former Director at Example Co**\n| [Book Now](https://example.com/book) | <br> |\n| --- | --- |`).join("\n\n");
  const groups = splitGroupedExpertInput(raw);
  assert.deepEqual(groups.map(group => group.name), labels);
  assert.deepEqual(groups.map(group => group.blocks.map((block, index) => parseExpert(block, index).number)), ids.map(id => [`#${id}`]));
  const used = new Set();
  const first = allocateAngleName(`${"Common prefix ".repeat(5)}technical`, used);
  const second = allocateAngleName(`${"Common prefix ".repeat(5)}purchasing`, used);
  assert.ok(first.endsWith("technical"));
  assert.ok(second.endsWith("purchasing"));
  assert.notEqual(first, second);
  assert.ok(allocateAngleName(first, used).endsWith("technical (2)"));
  const tabs = new Set();
  assert.notEqual(allocateSheetName(first, tabs), allocateSheetName(second, tabs));
});

test("normalizes invalid and long names without producing duplicate Excel names", () => {
  const used = new Set();
  const first = allocateSheetName(`'${"A".repeat(45)} / invalid?'`, used);
  const second = allocateSheetName(first.toLowerCase(), used);
  assert.equal(first.length, 31);
  assert.ok(second.length <= 31);
  assert.notEqual(first.toLowerCase(), second.toLowerCase());
  assert.doesNotMatch(first, /[\\/:*?\[\]]/);
});

const experts = [
  { id: "one", sheetName: "angle1", sheetNames: ["angle1"] },
  { id: "two", sheetName: "angle2", sheetNames: ["angle2"] },
];

test("moving into angle2 removes angle1 membership without removing the expert", () => {
  const result = applySheetSelection(experts, "angle2", ["one", "two"], "move");
  assert.deepEqual(result.map(memberSheets), [["angle2"], ["angle2"]]);
  assert.equal(result.length, 2);
  assert.deepEqual(memberSheets(experts[0]), ["angle1"]);
});

test("explicit copying keeps both memberships and cannot duplicate a row", () => {
  const result = applySheetSelection(experts, "angle2", ["one", "two"], "copy");
  assert.deepEqual(memberSheets(result[0]), ["angle1", "angle2"]);
  assert.deepEqual(memberSheets(applySheetSelection(result, "angle2", ["one", "two"], "copy")[0]), ["angle1", "angle2"]);
});

test("deselecting an expert keeps it available for reassignment", () => {
  const result = applySheetSelection(experts, "angle1", [], "move");
  assert.deepEqual(memberSheets(result[0]), ["Unassigned"]);
  assert.equal(result.length, experts.length);
  const reassigned = applySheetSelection(result, "angle2", ["one", "two"], "copy");
  assert.deepEqual(memberSheets(reassigned[0]), ["angle2"]);
});

test("existing explicit copies survive opening and saving their sheet unchanged", () => {
  const copied = applySheetSelection(experts, "angle2", ["one", "two"], "copy");
  assert.deepEqual(memberSheets(applySheetSelection(copied, "angle2", ["one", "two"], "move")[0]), ["angle1", "angle2"]);
});

test("all names must be confirmed; a new or renamed sheet blocks export again", () => {
  assert.equal(sheetsAreConfirmed(["A", "B"], ["A"]), false);
  assert.equal(sheetsAreConfirmed(["A", "B"], ["A", "B"]), true);
  assert.equal(sheetsAreConfirmed(["A", "C"], ["A", "B"]), false);
  assert.equal(sheetsAreConfirmed([], []), false);
});

test("long international company lists produce bounded links with no omitted companies", () => {
  const names = Array.from({ length: 250 }, (_, index) => `企业 ${index} (Japan) – Advanced Materials & Research`);
  const keywords = `(${formatNaviKeywordGroup("R&D, Engineer")}) AND (${formatNaviKeywordGroup("Asia,日本")})`;
  for (const mode of ["PAST", "CURRENT"]) {
    const batches = buildNaviBatches(names, mode, keywords);
    assert.ok(batches.length > 1);
    assert.deepEqual(batches.flatMap((batch) => batch.companies), names);
    for (const batch of batches) {
      assert.ok(batch.companies.length <= NAVI_MAX_COMPANIES);
      assert.ok(batch.url.length <= NAVI_MAX_URL_LENGTH);
      assert.match(batch.url, /keywords%3A/);
      if (mode === "PAST") assert.match(batch.url, /selectionType%3AEXCLUDED/);
      else assert.doesNotMatch(batch.url, /PAST_COMPANY|EXCLUDED/);
    }
  }
});

test("company parentheses and apostrophes are encoded, duplicates do not create extra filters", () => {
  const batches = buildNaviBatches(["O'Reilly (Japan)", "O'Reilly (Japan)"], "CURRENT", "");
  assert.equal(batches[0].companies.length, 1);
  assert.match(batches[0].url, /O%2527Reilly%2520%2528Japan%2529/);
});

test("keyword-only searches have no empty company filter", () => {
  const [batch] = buildNaviBatches([], "PAST", "(Engineer OR Director)");
  assert.doesNotMatch(batch.url, /filters%3AList/);
  assert.match(batch.url, /keywords%3A/);
  assert.deepEqual(buildNaviBatches([], "PAST", ""), []);
});

test("oversized individual terms are surfaced instead of silently dropping data", () => {
  assert.throws(() => buildNaviBatches(["企业".repeat(1000)], "PAST", ""), /SEARCH_TERM_TOO_LONG/);
});

test("comment and past-experience headings keep unnumbered comments in Screening", () => {
  const intro = "This expert led sales. Their previous comments were useful, and their past experience includes electronics.";
  for (const label of ["Previous Comments", "Previous Comments:", "【comments】", "[past experience]", "Past Experience:", "(Comments)"]) {
    const record = parseExpert(`#1.1 - Example Expert - Former Director at Example Co\n\n${intro}\n\n${label}\n• Can discuss channel strategy.\n• Can discuss market size.\n\nEmployment History:\nJan 2020 - Dec 2024\nExample Co - Director\n\nHourly Fee: USD1180.00`, 0);
    assert.equal(record.introduction, intro, label);
    assert.equal(record.screening, "• Can discuss channel strategy.\n• Can discuss market size.", label);
    assert.doesNotMatch(record.screening, /Employment History|1180/);
  }
  assert.equal(parseExpert(`#1.1 - Example Expert - Former Director at Example Co\n\n${intro}`, 0).screening, "");
});

test("Markdown profile tables preserve group names, comments and per-expert credit fees", () => {
  const raw = `| **Supplier angle** |\n| --- |\n| **#1.1 - First Person - Former Director at Example Co (01/2020 - 12/2024)** |\n| --- |\n| This expert led sales.<br><br>Previous Comments<br>• Knows the market. |\n| --- |\nEmployment History:\n| Jan 2020 | - | Dec 2024 | <br> | **Example Co** | - | Director |\n| --- | --- | --- | --- | --- | --- | --- |\n\n| **#1.2 - Second Person - Current Manager at Another Co (01/2025 - Present)** |\n| --- |\n| This expert leads purchasing.<br><br>[past experience]<br>• Knows distribution. |\n| --- |\n| *NB: Please note that this specialist would be charged at 1.50x of your normal rate.* |\n| --- |`;
  const [group] = splitGroupedExpertInput(raw);
  assert.equal(group.name, "Supplier angle");
  assert.equal(group.blocks.length, 2);
  const records = group.blocks.map((block, index) => parseExpert(block, index, { defaultFeeCredits: 1 }));
  assert.deepEqual(records.map(record => record.fee), ["1 credit", "1.5 credits"]);
  assert.equal(records[0].screening, "• Knows the market.");
  assert.equal(records[1].screening, "• Knows distribution.");
  assert.match(records[0].employmentHistory, /Jan 2020 - Dec 2024\nExample Co - Director/);
  for (const record of records) assert.doesNotMatch(record.title + record.screening + record.employmentHistory, /<br>|\*\*|\| ---|charged at/);
});

test("credit fees support explicit units and rate multipliers while preserving currency fees", () => {
  const raw = "#1.1 - Example Expert - Former Director at Example Co\n\nThis expert grew sales 2x and managed a team of 3.\n\n";
  for (const [suffix, expected] of [["", "1 credit"], ["1 credit", "1 credit"], ["1.5credit", "1.5 credits"], ["2 credits", "2 credits"], ["1.50x", "1.5 credits"], ["2x", "2 credits"], ["3×", "3 credits"], ["Fee: 2x", "2 credits"], ["This specialist would be charged at 2.00x of your normal rate.", "2 credits"], ["Hourly Fee: USD1180.00", "Hourly Fee: USD1180.00"], ["Hourly Fee: JPY150000", "Hourly Fee: JPY150000"]]) {
    assert.equal(parseExpert(raw + suffix, 0, { defaultFeeCredits: 1 }).fee, expected, suffix);
  }
  assert.equal(parseExpert(raw, 0).fee, "", "Implicit one-credit pricing is limited to the Excel Pro workflow");
  assert.equal(parseExpert(raw + "Hourly Fee: USD1180.00\nCharged at 1.5x of your normal rate.", 0, { defaultFeeCredits: 1 }).fee, "Hourly Fee: USD1180.00");
  assert.equal(parseExpert(raw + "Credits: 1.5", 0, { defaultFeeCredits: 1 }).fee, "1.5 credits");
  const badge = parseExpert("#1.1 - Example Expert - Former Director at Example Co 2x", 0, { defaultFeeCredits: 1 });
  assert.equal(badge.fee, "2 credits");
  assert.equal(badge.company, "Example Co");
  assert.equal(badge.title, "Former Director at Example Co");
});
