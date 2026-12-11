"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import type { DataConnection, Peer as PeerInstance } from "peerjs";
import { splitGroupedExpertInput, applySheetSelection, allocateAngleName, RESERVED_SHEET_NAMES, sheetsAreConfirmed } from "../lib/sheet-groups";
import { cleanText, removeAvailabilityPlaceholder, createStableId, comparableText, personKey, excelCellText, splitExpertBlocks, screeningMarkerRegex, screeningMarkers, findRoleDateEnd, findScreeningBoundary, matchIndex, firstPositive, sectionAfter, formatEmploymentHistory, formatAvailability, formatScreening, companyKey, parseCompany, parseTitle, relatedHistory, calculateWarnings, parseExpert, parseExperts } from "../lib/expert-parser";
import type { ExpertRecord } from "../lib/expert-parser";
import { readSlackHeadlinePeriod, slackAvailabilityTitle, slackAvailabilityRows, hasSlackAvailability, formatSlackAvailabilityRows, formatSlackAvailabilityRowsHtml, formatSlackAvailabilityCopy, formatSlackAvailabilityCopyHtml, formatAllSlackAvailabilityCopies } from "../lib/slack-availability";
import { ProSheetOrganizer } from "./components/pro-sheet-organizer";
import { MONTHS, WEEKDAYS } from "../lib/expert-parser";
import { NaviPanel } from "./components/navi-panel";
import { EmailTemplatePanel } from "./components/email-template-panel";
import { chooseProfileClipboardText, clipboardNodeToText } from "../lib/profile-clipboard";

type Language = "ja" | "en" | "zh";
type SheetMode = "single" | "perExpert" | "custom";
type WorkflowMode = "create" | "update";
type UpdateSummaryLanguage = "ja" | "en";
type ToolView =
  | "excel-pro"
  | "slack"
  | "teams"
  | "email"
  | "navi";
type NaviLanguage = "en" | "ja" | "zh_cn" | "zh_tw" | "mn";
type SlackExpertRecord = ExpertRecord & {
  headlinePeriod: string;
  location: string;
  screeningLabel: string;
  screeningText: string;
};

type SlackHistoryItem = {
  date: string;
  detail: string;
};

const DATA_FIELDS = [
  "number",
  "name",
  "company",
  "title",
  "relevantExperience",
  "employmentHistory",
  "introduction",
  "screening",
  "fee",
  "availability",
] as const;

type DataField = (typeof DATA_FIELDS)[number];
type ComparisonStatus = "new" | "changed" | "unchanged";

type ComparisonChange = {
  field: DataField;
  oldValue: string;
  newValue: string;
  useLatest: boolean;
};

type ComparisonItem = {
  id: string;
  status: ComparisonStatus;
  latest: ExpertRecord;
  existingId: string;
  changes: ComparisonChange[];
  matchedBy: "stable" | "name-company" | "name" | "number" | "new";
};

type ImportedWorkbookSummary = {
  fileName: string;
  sheetNames: string[];

};

type UpdateSummaryStatus =
  | "new"
  | "updated"
  | "unchanged"
  | "retained"
  | "removed";

type UpdateSummaryChange = {
  field: DataField | "sheetName";
  oldValue: string;
  newValue: string;
};

type UpdateSummaryEntry = {
  status: UpdateSummaryStatus;
  number: string;
  name: string;
  company: string;
  changes: UpdateSummaryChange[];
};

const EXCEL_HEADERS = [
  "番号",
  "名前",
  "企業",
  "関連経歴",
  "過去の経歴",
  "紹介",
  "スクリーニング質問に対する回答",
  "金額",
  "インタビュー可能な日付・候補",
] as const;

const TAYA_META_SHEET = "_TAYA_META";
const TAYA_META_MARKER = "TAYA_TOOL_EXPERT_LIST";
const GLOBAL_LANGUAGE_KEY = "tayaGlobalLanguageV1";
const GLOBAL_LANGUAGES: NaviLanguage[] = ["en", "ja", "zh_cn", "zh_tw", "mn"];

const translations = {
  ja: {
    title: "Taya Expert List Builder",
    version: "v1.8",
    subtitle: "エキスパート情報を貼り付け、Excel リストをすぐに作成できます。",
    privacy: "入力内容はブラウザ内だけで処理され、サーバーへ送信・保存されません。",
    modeCreate: "新しいExcelを作成",
    modeUpdate: "既存Excelを更新",
    updateUploadTitle: "更新するExcelをアップロード",
    updateUploadHelp: "Taya Toolで作成したExcel（C–K列の専用テンプレート）のみ対応しています。",
    chooseExcel: "Excelを選択",
    readingExcel: "Excelを読み込み中…",
    uploadedExcel: "Excelを読み込みました",
    invalidExcel: "Taya Toolで作成された対応Excelではありません。",
    uploadRequired: "先に更新するExcelをアップロードしてください。",
    latestInfoTitle: "最新のエキスパート情報",
    latestInfoHelp: "最新情報を貼り付けると、旧Excelと比較して変更点を表示します。",
    compareTitle: "変更内容を確認",
    compareHelp: "変更された項目は最新内容が選択されています。必要な項目だけ旧内容に戻せます。",
    statusNew: "新規",
    statusChanged: "変更あり",
    statusUnchanged: "変更なし",
    statusRetained: "旧表のまま保持",
    oldValue: "旧内容",
    newValue: "最新内容",
    useLatest: "最新を使用",
    useOld: "旧内容を使用",
    acceptAll: "すべて最新を使用",
    keepAll: "すべて旧内容を使用",
    newExpertHelp: "新しいエキスパートとして追加されます。",
    unchangedHelp: "旧Excelから変更は検出されませんでした。",
    updateParsed: "最新情報を比較しました。変更内容をご確認ください。",
    inputTitle: "1. エキスパート情報を貼り付け",
    inputHelp:
      "#1.1 / #A-2 - Name - … のような形式に対応しています。複数名も自動で分割します。",
    rawLabel: "エキスパート情報",
    rawPlaceholder: "ここにエキスパート情報を貼り付けてください…",
    parse: "解析する",
    clear: "すべてクリア",
    resultTitle: "2. 抽出結果を確認・修正",
    resultHelp:
      "複数名を個別に確認・修正できます。紹介文とQ&Aも抽出結果から直接編集できます。",
    experts: "名を抽出",
    noResults: "解析後、ここに抽出結果が表示されます。",
    remove: "このエキスパートを削除",
    warning: "要確認",
    sheetPlanner: "Sheet の分け方",
    sheetModeSingle: "全員を1つのSheetにまとめる",
    sheetModePerExpert: "1名につき1つのSheetを作る",
    sheetModeCustom: "Sheetを自由に分ける（ドラッグ）",
    singleSheetName: "Sheet名",
    customSheetHelp: "各Sheetと所属エキスパートを下に直接表示します。同じエキスパートを複数のSheetへコピーできます。",
    perExpertSheetHelp: "番号と名前を使って、エキスパートごとにSheetを作成します。",
    openSheetOrganizer: "Sheet管理画面を開く",
    organizerTitle: "Sheetを自由に分ける",
    organizerHelp: "エキスパートをドラッグすると別のSheetへ移動します。複数のangleで使う場合は、コピー欄から追加してください。",
    newSheetPlaceholder: "新しいSheet名",
    addSheet: "Sheetを追加",
    emptySheet: "まだエキスパートはいません",
    dragHint: "ドラッグして移動",
    copyAction: "コピー",
    copyToSheet: "コピー先Sheet",
    copyExpert: "このSheetにエキスパートをコピー",
    selectExpert: "エキスパートを選択…",
    removeFromSheet: "このSheetから外す",
    deleteSheet: "空のSheetを削除",
    done: "完了",
    exportTitle: "3. Excel を作成",
    exportHelp:
      "必要に応じてExpert Summaryを追加し、テンプレートの C–K 列構成を保って出力します。",
    generateExpertSummary: "Expert Summaryを追加",
    expertSummaryHelp: "全エキスパートの番号、名前、企業、Current Title、所属Sheetを一覧にします。",
    expertSummaryExample: "出力イメージ",
    generateUpdateSummary: "Update Summaryを追加",
    updateSummaryHelp: "最終的に採用した変更だけをまとめたSheetをExcelに追加します。",
    updateSummaryLanguage: "Summary language",
    updateSummaryReady: "Update SummaryをExcelに追加します",
    fileName: "ファイル名",
    export: "Excel をダウンロード",
    exporting: "Excel を作成中…",
    exported: "Excel を作成し、ダウンロードを開始しました。",
    parsed: "名のエキスパートを抽出しました。内容をご確認ください。",
    parseError:
      "「#番号 - Name - …」で始まるエキスパート情報を見つけられませんでした。",
    exportError: "Excel の作成に失敗しました。もう一度お試しください。",
    exportEmpty: "先にエキスパート情報を解析してください。",
    fields: {
      number: "番号",
      name: "名前",
      company: "企業",
      title: "Current Title",
      relevantExperience: "関連経歴",
      employmentHistory: "過去の経歴",
      introduction: "紹介",
      screening: "スクリーニング質問に対する回答",
      fee: "金額",
      availability: "インタビュー可能な日付・候補",
      sheetName: "出力先Sheet名",
    },
  },
  en: {
    title: "Taya Expert List Builder",
    version: "v1.8",
    subtitle: "Paste expert profiles and turn them into a client-ready Excel list.",
    privacy: "Everything is processed in your browser. Nothing is uploaded or stored.",
    modeCreate: "Create a new Excel",
    modeUpdate: "Update an existing Excel",
    updateUploadTitle: "Upload the Excel to update",
    updateUploadHelp: "Only Excel files created by Taya Tool with the dedicated C–K template are supported.",
    chooseExcel: "Choose Excel",
    readingExcel: "Reading Excel…",
    uploadedExcel: "Excel loaded",
    invalidExcel: "This is not a supported Excel created by Taya Tool.",
    uploadRequired: "Upload the Excel you want to update first.",
    latestInfoTitle: "Latest expert information",
    latestInfoHelp: "Paste the latest profiles to compare them with the uploaded Excel.",
    compareTitle: "Review changes",
    compareHelp: "Latest values are selected by default. You can keep any old value field by field.",
    statusNew: "New",
    statusChanged: "Changed",
    statusUnchanged: "Unchanged",
    statusRetained: "Retained from old file",
    oldValue: "Old value",
    newValue: "Latest value",
    useLatest: "Use latest",
    useOld: "Keep old",
    acceptAll: "Use all latest values",
    keepAll: "Keep all old values",
    newExpertHelp: "This expert will be added as a new record.",
    unchangedHelp: "No changes were detected from the uploaded Excel.",
    updateParsed: "Latest information compared. Please review the changes.",
    inputTitle: "1. Paste expert information",
    inputHelp:
      "Supports numeric or letter-based IDs such as #1.1 and #A-2. Multiple experts are separated automatically.",
    rawLabel: "Expert information",
    rawPlaceholder: "Paste expert information here…",
    parse: "Parse experts",
    clear: "Clear all",
    resultTitle: "2. Review and edit",
    resultHelp:
      "Review and edit multiple experts individually, including the introduction and screening Q&A.",
    experts: "experts found",
    noResults: "Parsed experts will appear here.",
    remove: "Remove this expert",
    warning: "Check",
    sheetPlanner: "Sheet layout",
    sheetModeSingle: "Put all experts in one sheet",
    sheetModePerExpert: "Create one sheet per expert",
    sheetModeCustom: "Arrange sheets freely (drag and drop)",
    singleSheetName: "Sheet name",
    customSheetHelp: "See every sheet and its experts below. An expert can be copied to more than one sheet.",
    perExpertSheetHelp: "A separate sheet will be created for each expert using their number and name.",
    openSheetOrganizer: "Open sheet organizer",
    organizerTitle: "Arrange sheets freely",
    organizerHelp: "Drag an expert to move it to another sheet. Use the copy field when the same expert is needed in multiple angles.",
    newSheetPlaceholder: "New sheet name",
    addSheet: "Add sheet",
    emptySheet: "No experts in this sheet yet",
    dragHint: "Drag to move",
    copyAction: "Copy",
    copyToSheet: "Copy to sheet",
    copyExpert: "Copy an expert to this sheet",
    selectExpert: "Select an expert…",
    removeFromSheet: "Remove from this sheet",
    deleteSheet: "Delete empty sheet",
    done: "Done",
    exportTitle: "3. Create Excel",
    exportHelp:
      "Optionally adds an Expert Summary while keeping the template’s C–K column structure.",
    generateExpertSummary: "Add Expert Summary",
    expertSummaryHelp: "Lists every expert’s number, name, company, current title, and destination sheet.",
    expertSummaryExample: "Example",
    generateUpdateSummary: "Add Update Summary",
    updateSummaryHelp: "Adds a sheet summarizing only the final changes you accepted.",
    updateSummaryLanguage: "Summary language",
    updateSummaryReady: "The Update Summary will be added to the Excel file",
    fileName: "File name",
    export: "Download Excel",
    exporting: "Creating Excel…",
    exported: "The Excel file was created and the download has started.",
    parsed: "experts extracted. Please review the fields below.",
    parseError: "No expert block beginning with “#ID - Name - …” was found.",
    exportError: "The Excel file could not be created. Please try again.",
    exportEmpty: "Parse at least one expert first.",
    fields: {
      number: "Number",
      name: "Name",
      company: "Company",
      title: "Current Title",
      relevantExperience: "Relevant experience",
      employmentHistory: "Employment history",
      introduction: "Introduction",
      screening: "Screening Q&A",
      fee: "Fee",
      availability: "Availability",
      sheetName: "Destination sheet",
    },
  },
  zh: {
    title: "Taya Expert List Builder",
    version: "v1.8",
    subtitle: "粘贴专家资料，一键整理并生成客户用 Excel 名单。",
    privacy: "所有内容仅在浏览器内处理，不会上传或保存到服务器。",
    modeCreate: "创建新的Excel",
    modeUpdate: "更新现有Excel",
    updateUploadTitle: "上传需要更新的Excel",
    updateUploadHelp: "仅支持由Taya Tool生成、使用C–K列专用模板的Excel。",
    chooseExcel: "选择Excel",
    readingExcel: "正在读取Excel……",
    uploadedExcel: "Excel读取成功",
    invalidExcel: "这不是由Taya Tool生成的受支持Excel。",
    uploadRequired: "请先上传需要更新的Excel。",
    latestInfoTitle: "最新专家信息",
    latestInfoHelp: "粘贴最新资料后，系统会与旧Excel比较并显示变化。",
    compareTitle: "确认变化内容",
    compareHelp: "有变化的字段默认使用最新内容，也可以逐项保留旧内容。",
    statusNew: "新增",
    statusChanged: "有变化",
    statusUnchanged: "无变化",
    statusRetained: "保留旧表内容",
    oldValue: "旧内容",
    newValue: "最新内容",
    useLatest: "使用最新内容",
    useOld: "保留旧内容",
    acceptAll: "全部使用最新内容",
    keepAll: "全部保留旧内容",
    newExpertHelp: "将作为新专家添加到Excel。",
    unchangedHelp: "与上传的旧Excel相比没有检测到变化。",
    updateParsed: "最新资料比较完成，请确认变化内容。",
    inputTitle: "1. 粘贴专家信息",
    inputHelp:
      "支持 #1.1、#A-2 等数字或字母编号，也可以一次粘贴多位专家。",
    rawLabel: "专家信息",
    rawPlaceholder: "请在这里粘贴专家信息……",
    parse: "解析专家",
    clear: "全部清空",
    resultTitle: "2. 确认并修改结果",
    resultHelp: "可以逐一确认和修改多位专家，包括专家介绍和筛选问答。",
    experts: "位专家",
    noResults: "解析后的专家资料会显示在这里。",
    remove: "删除这位专家",
    warning: "需确认",
    sheetPlanner: "Sheet 分组方式",
    sheetModeSingle: "全部专家放在同一个Sheet",
    sheetModePerExpert: "每位专家单独一个Sheet",
    sheetModeCustom: "自由安排Sheet（拖拽）",
    singleSheetName: "Sheet名称",
    customSheetHelp: "下方会直接显示每个Sheet及其中的专家。同一位专家可以复制到多个Sheet。",
    perExpertSheetHelp: "系统会使用编号和姓名，为每位专家建立单独的Sheet。",
    openSheetOrganizer: "打开Sheet管理窗口",
    organizerTitle: "自由安排Sheet",
    organizerHelp: "拖拽专家会将其移动到另一个Sheet。同一位专家需要用于多个angle时，请使用复制选项。",
    newSheetPlaceholder: "新的Sheet名称",
    addSheet: "新增Sheet",
    emptySheet: "这个Sheet中还没有专家",
    dragHint: "拖拽移动",
    copyAction: "复制",
    copyToSheet: "复制到Sheet",
    copyExpert: "复制专家到这个Sheet",
    selectExpert: "选择专家……",
    removeFromSheet: "从这个Sheet移除",
    deleteSheet: "删除空Sheet",
    done: "完成",
    exportTitle: "3. 生成 Excel",
    exportHelp: "可按需添加 Expert Summary，并保留模板的 C–K 列结构。",
    generateExpertSummary: "添加 Expert Summary",
    expertSummaryHelp: "汇总所有专家的编号、姓名、企业、Current Title及所属Sheet。",
    expertSummaryExample: "示例",
    generateUpdateSummary: "添加 Update Summary",
    updateSummaryHelp: "在Excel中添加一个Sheet，仅汇总最终采用的变更。",
    updateSummaryLanguage: "Summary语言",
    updateSummaryReady: "Update Summary将加入Excel",
    fileName: "文件名",
    export: "下载 Excel",
    exporting: "正在生成 Excel……",
    exported: "Excel 已生成并开始下载。",
    parsed: "位专家已成功解析，请确认以下内容。",
    parseError: "没有找到以“#编号 - Name - …”开头的专家资料。",
    exportError: "Excel 生成失败，请重试。",
    exportEmpty: "请先解析至少一位专家。",
    fields: {
      number: "编号",
      name: "姓名",
      company: "企业",
      title: "Current Title",
      relevantExperience: "相关经历",
      employmentHistory: "全部工作经历",
      introduction: "专家介绍",
      screening: "筛选问题与回答",
      fee: "金额",
      availability: "可访谈日期与时间",
      sheetName: "输出Sheet名称",
    },
  },
} as const;

const updateSummaryText = {
  ja: {
    sheetName: "更新サマリー",
    title: "Update Summary",
    generatedOn: "作成日",
    sourceFile: "更新元ファイル",
    status: "ステータス",
    number: "番号",
    name: "名前",
    company: "企業",
    updatedItems: "更新項目",
    details: "変更内容",
    statuses: {
      new: "新規追加",
      updated: "更新あり",
      unchanged: "変更なし",
      retained: "旧表より保持",
      removed: "削除",
    },
    fields: {
      number: "番号",
      name: "名前",
      company: "企業",
      title: "Current Title",
      relevantExperience: "関連経歴",
      employmentHistory: "過去の経歴",
      introduction: "紹介",
      screening: "スクリーニング回答",
      fee: "金額",
      availability: "Availability",
      sheetName: "Sheet",
    },
    addedDetail: "エキスパートリストに新規追加",
    unchangedDetail: "最終出力に変更なし",
    retainedDetail: "最新情報には含まれず、旧表の内容を保持",
    removedDetail: "最終出力から削除",
    updatedDetail: "更新",
  },
  en: {
    sheetName: "Update Summary",
    title: "Update Summary",
    generatedOn: "Generated on",
    sourceFile: "Source file",
    status: "Status",
    number: "Number",
    name: "Name",
    company: "Company",
    updatedItems: "Updated items",
    details: "Change details",
    statuses: {
      new: "New expert",
      updated: "Updated",
      unchanged: "Unchanged",
      retained: "Retained from old file",
      removed: "Removed",
    },
    fields: {
      number: "Number",
      name: "Name",
      company: "Company",
      title: "Current Title",
      relevantExperience: "Relevant experience",
      employmentHistory: "Employment history",
      introduction: "Introduction",
      screening: "Screening Q&A",
      fee: "Fee",
      availability: "Availability",
      sheetName: "Sheet",
    },
    addedDetail: "Added to the expert list",
    unchangedDetail: "No change in the final output",
    retainedDetail: "Not included in the latest input; retained from the old file",
    removedDetail: "Removed from the final output",
    updatedDetail: "Updated",
  },
} as const;

function todayForDateInput() {
  const now = new Date();
  const local = new Date(now.getTime() - now.getTimezoneOffset() * 60_000);
  return local.toISOString().slice(0, 10);
}

function extractScreeningLabel(block: string) {
  // Use the same boundary as the Q&A extractor so wrapped labels are kept
  // intact and their parentheses cannot leak into the introduction or answers.
  const boundary = findScreeningBoundary(block);
  if (boundary && boundary.contentStart > boundary.markerIndex) {
    const label = cleanText(block.slice(boundary.markerIndex, boundary.contentStart));
    return /[\]】)）:]$/.test(label) ? label : `${label}:`;
  }
  return "Screening Questions:";
}

function extractSlackScreeningText(block: string) {
  const boundary = findScreeningBoundary(block);
  if (!boundary) return "";

  const tail = block.slice(boundary.contentStart);
  const end = firstPositive(
    matchIndex(tail, /Employment History\s*:/i),
    matchIndex(tail, /Availability\s*:/i),
    matchIndex(tail, /Hourly Fee\s*:/i),
  );

  return removeAvailabilityPlaceholder(end >= 0 ? tail.slice(0, end) : tail)
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function extractExpertLocation(block: string) {
  const location = block.match(
    /This\s+(?:specialist|expert)\s+is\s+based\s+in\s+(.+?)\.(?=\s|$)/i,
  );
  return location ? cleanText(location[1]) : "";
}

function slackHistoryItems(source: string): SlackHistoryItem[] {
  const lines = formatEmploymentHistory(source)
    .split("\n")
    .map((line) => cleanText(line))
    .filter(Boolean);

  const datePattern = new RegExp(
    `^((?:${MONTHS})\\s+\\d{4}\\s*-\\s*(?:Present|(?:${MONTHS})\\s+\\d{4}))(?:\\s+(.+))?$`,
    "i",
  );
  const items: SlackHistoryItem[] = [];

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index];
    const match = line.match(datePattern);
    if (!match) {
      items.push({ date: "", detail: line });
      continue;
    }

    let detail = cleanText(match[2] ?? "");
    const nextLine = lines[index + 1];
    if (!detail && nextLine && !datePattern.test(nextLine)) {
      detail = nextLine;
      index += 1;
    }
    items.push({ date: cleanText(match[1]), detail });
  }

  return items;
}

function slackExpertRoleKey(record: SlackExpertRecord) {
  return personKey(
    record.title
      .replace(/\[[^\]]*\]/g, " ")
      .replace(/[✅✔☑\uFE0F]/gu, " ")
      .replace(/^\s*(?:Former|Current)\s+/i, "")
      .replace(/\s+at\s+.+$/i, ""),
  );
}

function slackExpertHistoryPeriod(record: SlackExpertRecord) {
  const relevantItems = slackHistoryItems(record.relevantExperience).filter(
    (item) => item.date,
  );
  const allItems = slackHistoryItems(record.employmentHistory).filter(
    (item) => item.date,
  );
  const company = companyKey(record.company);
  const companyItems = allItems.filter(
    (item) => company && companyKey(item.detail).includes(company),
  );
  const candidates = relevantItems.length
    ? relevantItems
    : companyItems.length
      ? companyItems
      : [];

  if (!candidates.length) return "";

  const role = slackExpertRoleKey(record);
  if (!role) return candidates[0].date;

  const exactRole = candidates.find((item) => personKey(item.detail).includes(role));
  if (exactRole) return exactRole.date;

  const roleTokens = record.title
    .replace(/\[[^\]]*\]/g, " ")
    .replace(/[✅✔☑\uFE0F]/gu, " ")
    .replace(/^\s*(?:Former|Current)\s+/i, "")
    .replace(/\s+at\s+.+$/i, "")
    .toLocaleLowerCase()
    .split(/[^a-z0-9\p{L}]+/u)
    .filter((token) => token.length > 2);

  const ranked = candidates
    .map((item, index) => {
      const detail = item.detail.toLocaleLowerCase();
      const score = roleTokens.reduce(
        (total, token) => total + (detail.includes(token) ? 1 : 0),
        0,
      );
      return { item, index, score };
    })
    .sort((a, b) => b.score - a.score || a.index - b.index);

  return ranked[0]?.item.date ?? "";
}

function slackExpertListTitle(record: SlackExpertRecord) {
  if (record.headlinePeriod) return slackAvailabilityTitle(record);
  const period = slackExpertHistoryPeriod(record);
  return `${record.title}${period ? ` (${period})` : ""}`;
}

function slackAvailability(record: SlackExpertRecord) {
  const lines = formatAvailability(record.availability)
    .split("\n")
    .map((line) => cleanText(line))
    .filter(Boolean);
  const timeZone = lines.find((line) => /^Time Zone\s*:/i.test(line)) ?? "";
  return {
    heading: timeZone ? `Availability: ${timeZone}` : "Availability",
    slots: lines.filter((line) => line !== timeZone),
  };
}

function parseSlackExperts(raw: string, preserveTitleStatus = true) {
  return splitExpertBlocks(raw)
    .map((block, index) => {
      // A profile's status belongs to its source headline, not its presence
      // in the list or the screening content in its body.
      const record = parseExpert(block, index, { preserveTitleStatus });
      if (!record) return null;
      return {
        ...record,
        headlinePeriod: readSlackHeadlinePeriod(block),
        location: extractExpertLocation(block),
        screeningLabel: extractScreeningLabel(block),
        screeningText:
          extractSlackScreeningText(block) ||
          removeAvailabilityPlaceholder(record.screening),
      };
    })
    .filter((record): record is SlackExpertRecord => Boolean(record));
}

function formatSlackExpertBody(
  record: SlackExpertRecord,
  screeningStyle: "code" | "canvas" = "code",
) {
  const parts: string[] = [];
  if (record.introduction) parts.push(record.introduction);

  const screening = cleanText(record.screeningText);
  if (screening) {
    parts.push(
      screeningStyle === "code"
        ? `\`\`\`\n${record.screeningLabel}\n\n${screening}\n\`\`\``
        : `*${record.screeningLabel}*\n\n${screening}`,
    );
  }

  const history = slackHistoryItems(record.employmentHistory);
  if (history.length) {
    parts.push(
      `*Employment History*\n\n${history
        .map(({ date, detail }) => `• ${[date, detail].filter(Boolean).join(" | ")}`)
        .join("\n")}`,
    );
  }

  const availabilityRows = slackAvailabilityRows(record.availability);
  if (availabilityRows.length) {
    parts.push(formatSlackAvailabilityRows(availabilityRows));
  }

  if (record.location) {
    parts.push(`This specialist is based in ${record.location}.`);
  }
  if (record.fee) parts.push(`*${record.fee}*`);
  return parts.join("\n\n");
}

function formatSlackExpert(record: SlackExpertRecord) {
  return [
    `*${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}*`,
    formatSlackExpertBody(record),
  ]
    .filter(Boolean)
    .join("\n\n");
}

function formatSlackExpertForCombinedCopy(record: SlackExpertRecord) {
  const body = formatSlackExpertBody(record);
  const screening = cleanText(record.screeningText);
  const screeningBlock = screening
    ? `\`\`\`\n${record.screeningLabel}\n\n${screening}\n\`\`\``
    : "";
  const bodyParts = screeningBlock ? body.split(screeningBlock) : [body];
  const quote = (value: string) => {
    const trimmed = value.trim();
    if (!trimmed) return "";
    return trimmed
      .trim()
      .split("\n")
      .map((line) => (line ? `> ${line}` : ">"))
      .join("\n");
  };
  const quotedBody = bodyParts
    .map((part) => quote(part))
    .filter(Boolean)
    .join(screeningBlock ? `\n\n${screeningBlock}\n\n` : "\n\n");

  return [
    `*${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}*`,
    quotedBody,
  ]
    .filter(Boolean)
    .join("\n\n");
}

function escapeHtml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function slackHtmlText(value: string) {
  return escapeHtml(value).replace(/\n/g, "<br>");
}

function canvasParagraphHtml(value: string) {
  return `<p style="white-space:normal;overflow-wrap:anywhere;word-break:break-word;">${slackHtmlText(value)}</p>`;
}

function formatSlackExpertBodyHtml(
  record: SlackExpertRecord,
  screeningStyle: "code" | "canvas" = "code",
) {
  const blocks: string[] = [];
  if (record.introduction) {
    blocks.push(`<p>${slackHtmlText(record.introduction)}</p>`);
  }

  const screening = cleanText(record.screeningText);
  if (screening) {
    if (screeningStyle === "code") {
      blocks.push(
        `<pre><code>${escapeHtml(`${record.screeningLabel}\n\n${screening}`)}</code></pre>`,
      );
    } else {
      const screeningParagraphs = screening
        .split(/\n{2,}/)
        .map((paragraph) => paragraph.trim())
        .filter(Boolean)
        .flatMap((paragraph) =>
          paragraph
            .split("\n")
            .map((line) => line.trim())
            .filter(Boolean),
        )
        .map((line) => canvasParagraphHtml(line))
        .join("");
      blocks.push(
        `<p style="white-space:normal;overflow-wrap:anywhere;word-break:break-word;"><strong>${escapeHtml(record.screeningLabel)}</strong></p>${screeningParagraphs}`,
      );
    }
  }

  const history = slackHistoryItems(record.employmentHistory);
  if (history.length) {
    blocks.push(
      `<p><strong>Employment History</strong></p><ul>${history
        .map(({ date, detail }) => {
          const dateHtml = date ? `<strong>${escapeHtml(date)}</strong>` : "";
          const separator = date && detail ? " | " : "";
          return `<li>${dateHtml}${separator}${escapeHtml(detail)}</li>`;
        })
        .join("")}</ul>`,
    );
  }

  const availabilityRows = slackAvailabilityRows(record.availability);
  if (availabilityRows.length) {
    blocks.push(formatSlackAvailabilityRowsHtml(availabilityRows));
  }

  if (record.location) {
    blocks.push(`<p>${escapeHtml(`This specialist is based in ${record.location}.`)}</p>`);
  }
  if (record.fee) blocks.push(`<p><strong>${escapeHtml(record.fee)}</strong></p>`);
  return blocks.join("");
}

function formatSlackExpertHtml(record: SlackExpertRecord) {
  const header = `<p><strong>${escapeHtml(`${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}`)}</strong></p>`;
  return `<div>${header}${formatSlackExpertBodyHtml(record)}</div>`;
}

function formatSlackExpertHtmlForCombinedCopy(record: SlackExpertRecord) {
  const header = `<p><strong>${escapeHtml(`${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}`)}</strong></p>`;
  const body = formatSlackExpertBodyHtml(record);
  const screening = cleanText(record.screeningText);
  const screeningBlock = screening
    ? `<pre><code>${escapeHtml(`${record.screeningLabel}\n\n${screening}`)}</code></pre>`
    : "";
  const bodyParts = screeningBlock ? body.split(screeningBlock) : [body];
  const formattedBody = bodyParts
    .map((part) => part.trim())
    .filter(Boolean)
    .map((part) => `<blockquote>${part}</blockquote>`)
    .join(screeningBlock);
  return `<div>${header}${formattedBody}</div>`;
}

function formatSlackExpertForCanvas(record: SlackExpertRecord) {
  const parts = [`**${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}**`];

  if (record.introduction) parts.push(record.introduction);

  const screening = cleanText(record.screeningText);
  if (screening) {
    const compactScreening = screening
      .replace(/[ \t]+\n/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .replace(/\n+(?=Q(?:\d+)?[\s).:：])/gi, "\n\n");
    const callout = [
      "::: {.callout}",
      `**${record.screeningLabel}**`,
      compactScreening,
      ":::",
    ].join("\n");
    parts.push(callout);
  }

  const history = slackHistoryItems(record.employmentHistory);
  if (history.length) {
    parts.push(
      `**Employment History**\n${history
        .map(({ date, detail }) => `- ${[date, detail].filter(Boolean).join(" | ")}`)
        .join("\n")}`,
    );
  }

  const availabilityRows = slackAvailabilityRows(record.availability);
  if (availabilityRows.length) {
    parts.push(formatSlackAvailabilityRows(availabilityRows));
  }

  if (record.location) {
    parts.push(`This specialist is based in ${record.location}.`);
  }
  if (record.fee) parts.push(`**${record.fee}**`);

  return parts.join("\n\n");
}

function formatSlackExpertHtmlForCanvas(record: SlackExpertRecord) {
  const header = `<p><strong>${escapeHtml(`${record.number} - ${record.name} - ${slackAvailabilityTitle(record)}`)}</strong></p>`;
  const body = formatSlackExpertBodyHtml(record, "canvas");
  return `<div>${header}${body ? `<blockquote>${body}</blockquote>` : ""}</div>`;
}

function formatSlackExpertList(records: SlackExpertRecord[]) {
  return [
    "*Expert List*",
    "",
    ...records.map(
      (record) =>
        `• *${record.number} - ${record.name}* - ${slackExpertListTitle(record)}`,
    ),
  ].join("\n");
}

function formatSlackExpertListForCanvas(records: SlackExpertRecord[]) {
  return [
    "**Expert List**",
    ...records.map(
      (record) =>
        `- **${record.number} - ${record.name}** - ${slackExpertListTitle(record)}`,
    ),
  ].join("\n");
}

function formatSlackExpertListHtml(records: SlackExpertRecord[]) {
  return `<div><p><strong>Expert List</strong></p><ul>${records
    .map(
      (record) =>
        `<li><strong>${escapeHtml(`${record.number} - ${record.name}`)}</strong> - ${escapeHtml(slackExpertListTitle(record))}</li>`,
    )
    .join("")}</ul></div>`;
}

function formatSlackCanvas(records: SlackExpertRecord[]) {
  const expertDetails = records
    .map((record) => formatSlackExpertForCanvas(record))
    .join("\n\n---\n\n");
  return [formatSlackExpertListForCanvas(records), expertDetails]
    .filter(Boolean)
    .join("\n\n");
}

function formatSlackCanvasHtml(records: SlackExpertRecord[]) {
  const expertDetails = records
    .map((record) => formatSlackExpertHtmlForCanvas(record))
    .join("<br>");
  return `<div>${formatSlackExpertListHtml(records)}<br>${expertDetails}</div>`;
}

async function writeSlackClipboard(plainText: string, html: string) {
  // Preserve bold text through both the rich clipboard API and copy-event fallback.
  await writeExcelClipboard(plainText, html);
}

async function writeExcelClipboard(plainText: string, html: string) {
  try {
    if (navigator.clipboard.write && typeof ClipboardItem !== "undefined") {
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/plain": new Blob([plainText], { type: "text/plain" }),
          "text/html": new Blob([html], { type: "text/html" }),
        }),
      ]);
      return;
    }
  } catch {
    // Some browsers allow copying only through the active page selection.
  }

  let copiedRichData = false;
  const handleCopy = (event: ClipboardEvent) => {
    if (!event.clipboardData) return;
    event.clipboardData.setData("text/plain", plainText);
    event.clipboardData.setData("text/html", html);
    event.preventDefault();
    copiedRichData = true;
  };
  document.addEventListener("copy", handleCopy, { once: true });
  const copied = document.execCommand("copy");
  document.removeEventListener("copy", handleCopy);
  if (copied && copiedRichData) return;

  await navigator.clipboard.writeText(plainText);
}

async function writeCanvasClipboard(plainText: string) {
  // Slack Canvas prioritises rich clipboard HTML and can turn long screening
  // text into a horizontally scrolling code block. Plain text is intentional:
  // it guarantees normal Canvas line wrapping.
  await navigator.clipboard.writeText(plainText);
}

const TEAMS_MESSAGE_CHAR_LIMIT = 85000;

function teamsScreeningEntries(record: SlackExpertRecord) {
  const text = record.screeningText
    .trim()
    .replace(/\r\n?/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/\s+(?=(?:Q|A)\d*\s*[).:：])/gi, "\n");
  const entries: Array<{
    kind: "question" | "answer" | "text";
    label: string;
    content: string;
  }> = [];

  text.split("\n").forEach((rawLine) => {
    const line = rawLine.trim();
    if (!line) return;
    const question = line.match(/^(Q(?:\d+)?)\s*[).:：]\s*(.*)$/i);
    const answer = line.match(/^(A(?:\d+)?)\s*[).:：;；]\s*(.*)$/i);
    const translatedAnswer = line.match(/^回答\s*[:：;；]?\s*(.*)$/i);
    const arrowAnswer = line.match(/^(?:→|➡|➜)\s*(.*)$/);

    if (question) {
      entries.push({
        kind: "question",
        label: question[1].toUpperCase(),
        content: question[2].trim(),
      });
      return;
    }
    if (answer || translatedAnswer || arrowAnswer) {
      const match = answer || translatedAnswer || arrowAnswer;
      entries.push({
        kind: "answer",
        label: answer ? answer[1].toUpperCase() : "Answer",
        content: (match?.[2] ?? match?.[1] ?? "").trim(),
      });
      return;
    }

    const latest = entries[entries.length - 1];
    if (latest) {
      latest.content = [latest.content, line].filter(Boolean).join("\n");
    } else {
      entries.push({ kind: "text", label: "", content: line });
    }
  });

  return entries;
}

function formatTeamsExpert(record: SlackExpertRecord) {
  const parts: string[] = [
    `${record.number} - ${record.name}`,
    `✅ ${record.title}`,
  ];

  if (record.introduction) parts.push(record.introduction);

  const screening = teamsScreeningEntries(record);
  if (screening.length) {
    parts.push(
      [
        record.screeningLabel || "Screening Questions:",
        ...screening.map((entry) => {
          const marker =
            entry.kind === "question"
              ? `❓ ${entry.label}`
              : entry.kind === "answer"
                ? `✅ ${entry.label}`
                : "";
          return [marker, entry.content].filter(Boolean).join("\n");
        }),
      ].join("\n\n"),
    );
  }

  const history = slackHistoryItems(record.employmentHistory);
  if (history.length) {
    parts.push(
      [
        "EMPLOYMENT HISTORY",
        ...history.map(
          ({ date, detail }) => `• ${[date, detail].filter(Boolean).join(" | ")}`,
        ),
      ].join("\n"),
    );
  }

  const availability = slackAvailability(record);
  if (availability.slots.length) {
    parts.push(
      [
        availability.heading.toUpperCase(),
        ...availability.slots.map((slot) => `🔴 ${slot}`),
      ].join("\n"),
    );
  }

  if (record.location) {
    parts.push(`This specialist is based in ${record.location}.`);
  }
  if (record.fee) parts.push(record.fee);

  return parts.filter(Boolean).join("\n\n");
}

function formatTeamsExpertHtml(record: SlackExpertRecord) {
  const blocks: string[] = [
    `<p><strong>${escapeHtml(`${record.number} - ${record.name}`)}</strong><br><strong>${escapeHtml(`✅ ${record.title}`)}</strong></p>`,
  ];

  if (record.introduction) {
    blocks.push(`<p>${slackHtmlText(record.introduction)}</p>`);
  }

  const screening = teamsScreeningEntries(record);
  if (screening.length) {
    blocks.push(
      `<div><p><strong>${escapeHtml(record.screeningLabel || "Screening Questions:")}</strong></p>${screening
        .map(
          (entry) => {
            const marker =
              entry.kind === "question"
                ? `❓ ${entry.label}`
                : entry.kind === "answer"
                  ? `✅ ${entry.label}`
                  : "";
            return `<div style="margin:0 0 16px;white-space:normal;overflow-wrap:anywhere;word-break:break-word;">${marker ? `<p><strong>${escapeHtml(marker)}</strong></p>` : ""}<p>${slackHtmlText(entry.content)}</p></div>`;
          },
        )
        .join("")}</div>`,
    );
  }

  const history = slackHistoryItems(record.employmentHistory);
  if (history.length) {
    blocks.push(
      `<div><p><strong>EMPLOYMENT HISTORY</strong></p><ul>${history
        .map(
          ({ date, detail }) =>
            `<li>${escapeHtml([date, detail].filter(Boolean).join(" | "))}</li>`,
        )
        .join("")}</ul></div>`,
    );
  }

  const availability = slackAvailability(record);
  if (availability.slots.length) {
    blocks.push(
      `<div><p><strong>${escapeHtml(availability.heading.toUpperCase())}</strong></p><ul>${availability.slots
        .map((slot) => `<li>${escapeHtml(`🔴 ${slot}`)}</li>`)
        .join("")}</ul></div>`,
    );
  }

  if (record.location) {
    blocks.push(
      `<p>${escapeHtml(`This specialist is based in ${record.location}.`)}</p>`,
    );
  }
  if (record.fee) blocks.push(`<p><strong>${escapeHtml(record.fee)}</strong></p>`);

  return `<div style="white-space:normal;overflow-wrap:anywhere;word-break:break-word;">${blocks.join("")}</div>`;
}

function formatTeamsExpertList(records: SlackExpertRecord[]) {
  return [
    "EXPERT LIST",
    "",
    ...records.map(
      (record) => `• ${record.number} - ${record.name}\n  ✅ ${record.title}`,
    ),
  ].join("\n");
}

function formatTeamsExpertListHtml(records: SlackExpertRecord[]) {
  return `<div><p><strong>EXPERT LIST</strong></p><ul>${records
    .map(
      (record) =>
        `<li><strong>${escapeHtml(`${record.number} - ${record.name}`)}</strong><br>${escapeHtml(`✅ ${record.title}`)}</li>`,
    )
    .join("")}</ul></div>`;
}

function splitTeamsCopies(records: SlackExpertRecord[]) {
  if (!records.length) return [];
  const groups: SlackExpertRecord[][] = [];
  let current: SlackExpertRecord[] = [];
  let currentLength = formatTeamsExpertList(records).length + 500;

  records.forEach((record) => {
    const nextLength = formatTeamsExpert(record).length + 300;
    if (
      current.length > 0 &&
      currentLength + nextLength > TEAMS_MESSAGE_CHAR_LIMIT
    ) {
      groups.push(current);
      current = [];
      currentLength = 500;
    }
    current.push(record);
    currentLength += nextLength;
  });
  if (current.length) groups.push(current);

  return groups.map((group, index) => {
    const multiple = groups.length > 1;
    const partLabel = multiple
      ? `EXPERT PROFILES — PART ${index + 1} OF ${groups.length}`
      : "";
    const partLabelHtml = multiple
      ? `<p><strong>${escapeHtml(partLabel)}</strong></p>`
      : "";
    const listPlain = index === 0 ? formatTeamsExpertList(records) : "";
    const listHtml = index === 0 ? formatTeamsExpertListHtml(records) : "";
    const detailsPlain = group.map(formatTeamsExpert).join("\n\n────────────────────\n\n");
    const detailsHtml = group
      .map(formatTeamsExpertHtml)
      .join('<hr style="border:0;border-top:1px solid #d1d5db;margin:20px 0;">');
    return {
      plain: [listPlain, partLabel, detailsPlain].filter(Boolean).join("\n\n"),
      html: `<div>${listHtml}${partLabelHtml}${detailsHtml}</div>`,
    };
  });
}

const teamsTranslations = {
  en: {
    title: "Teams Expert Formatter",
    version: "v1.0",
    subtitle: "Create one clean expert format that reads well on both mobile and desktop.",
    privacy: "Everything is processed in your browser. Nothing is uploaded or stored.",
    inputTitle: "1. Paste expert profiles",
    inputHelp: "Paste one or many profiles. The same expert parser used by Slack is applied here.",
    label: "Expert information",
    placeholder: "Paste expert profiles here…",
    generate: "Create Teams posts",
    clear: "Clear all",
    results: "2. Copy to Teams",
    resultsHelp: "Uses normal paragraphs and bullets—no tables, code blocks, or horizontal scrolling.",
    empty: "Your Teams-ready expert posts will appear here.",
    copy: "Copy for Teams",
    copied: "Copied",
    copyList: "Copy expert list",
    copiedList: "Expert list copied",
    copyAll: "Copy all for Teams",
    copiedAll: "All experts copied",
    copyPart: "Copy Teams part",
    found: "experts formatted",
    parseError: "No expert profile beginning with #ID - Name - … was found.",
    edit: "Edit",
    doneEditing: "Done editing",
    editHelp: "Screening Questions is open by default. Expand another section only when needed.",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "Number, name & title",
    introductionGroup: "Expert introduction",
    historyGroup: "Employment, availability & fee",
    number: "Number",
    name: "Name",
    company: "Company",
    titleField: "Title",
    introduction: "Expert introduction",
    screeningLabel: "Screening heading",
    history: "Employment History",
    availability: "Availability",
    location: "Location",
    fee: "Fee",
  },
  ja: {
    title: "Teams Expert Formatter",
    version: "v1.0",
    subtitle: "スマートフォンとPCの両方で読みやすい、共通のTeams形式を作成します。",
    privacy: "入力内容はブラウザ内だけで処理され、アップロードや保存はされません。",
    inputTitle: "1. エキスパート情報を貼り付け",
    inputHelp: "1名または複数名を貼り付けられます。Slackと同じ認識方法を使用します。",
    label: "エキスパート情報",
    placeholder: "ここにエキスパート情報を貼り付けてください…",
    generate: "Teams用に整形",
    clear: "すべてクリア",
    results: "2. Teamsへコピー",
    resultsHelp: "表・コードブロック・横スクロールを使わず、通常の段落と箇条書きで整形します。",
    empty: "整形したTeams投稿がここに表示されます。",
    copy: "Teams用にコピー",
    copied: "コピーしました",
    copyList: "Expert Listをコピー",
    copiedList: "Expert Listをコピーしました",
    copyAll: "Teams用に全員コピー",
    copiedAll: "全員をコピーしました",
    copyPart: "Teams用パートをコピー",
    found: "名を整形",
    parseError: "#番号 - Name - … で始まるエキスパート情報が見つかりませんでした。",
    edit: "編集",
    doneEditing: "編集を完了",
    editHelp: "Screening Questionsは最初から開いています。必要な項目だけ展開してください。",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "番号・名前・タイトル",
    introductionGroup: "エキスパート紹介",
    historyGroup: "経歴・Availability・Fee",
    number: "番号",
    name: "名前",
    company: "Company",
    titleField: "タイトル",
    introduction: "エキスパート紹介",
    screeningLabel: "Screening見出し",
    history: "Employment History",
    availability: "Availability",
    location: "所在地",
    fee: "Fee",
  },
  zh: {
    title: "Teams Expert Formatter",
    version: "v1.0",
    subtitle: "生成一套在手机和电脑上都清楚易读的 Teams 内容。",
    privacy: "所有内容只在浏览器中处理，不会上传或保存。",
    inputTitle: "1. 粘贴专家信息",
    inputHelp: "可以一次粘贴一位或多位专家，并使用与 Slack 相同的识别方式。",
    label: "专家信息",
    placeholder: "在这里粘贴专家信息…",
    generate: "生成 Teams 内容",
    clear: "全部清除",
    results: "2. 复制到 Teams",
    resultsHelp: "只使用自然换行和项目符号，不使用表格、代码框或横向滚动。",
    empty: "生成后的 Teams 内容会显示在这里。",
    copy: "复制到 Teams",
    copied: "已复制",
    copyList: "复制专家名单",
    copiedList: "专家名单已复制",
    copyAll: "复制全部到 Teams",
    copiedAll: "已复制全部专家",
    copyPart: "复制 Teams 分段",
    found: "位专家已生成",
    parseError: "没有找到以 #编号 - Name - … 开头的专家信息。",
    edit: "编辑",
    doneEditing: "完成编辑",
    editHelp: "Screening Questions 默认展开，其他项目只在需要时打开。",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "编号、姓名与 Title",
    introductionGroup: "专家介绍",
    historyGroup: "经历、Availability 与 Fee",
    number: "编号",
    name: "姓名",
    company: "Company",
    titleField: "Title",
    introduction: "专家介绍",
    screeningLabel: "Screening 标题",
    history: "Employment History",
    availability: "Availability",
    location: "所在地",
    fee: "Fee",
  },
} as const;

const slackTranslations = {
  en: {
    title: "Slack Expert Formatter",
    version: "v1.11",
    subtitle: "Turn multiple expert profiles into clean, copy-ready Slack posts.",
    privacy: "Everything is processed in your browser. Nothing is uploaded or stored.",
    inputTitle: "1. Paste expert profiles",
    inputHelp: "Use numeric or letter-based IDs such as #1.1 and #A-2. Paste one or many profiles at once.",
    label: "Expert information",
    placeholder: "Paste expert profiles here…",
    generate: "Create Slack posts",
    clear: "Clear all",
    results: "2. Copy to Slack",
    resultsHelp: "Availability uses one row per date, with dates and times in inline code. Canvas copy keeps Screening Questions in a callout.",
    empty: "Your Slack-ready expert posts will appear here.",
    copy: "Copy Slack message",
    copied: "Copied",
    copyAll: "Copy all Slack messages",
    copiedAll: "All Slack messages copied",
    copyCanvas: "Copy for Canvas",
    copiedCanvas: "Canvas copied",
    copyExpertList: "Copy expert list",
    copiedExpertList: "Expert list copied",
    copyAllCanvas: "Copy all for Canvas",
    copyAllExpertList: "Copy all expert lists",
    copyAvailability: "Availability",
    copiedAvailability: "Availability copied",
    copyAvailabilityWithIntroduction: "Availability + intro",
    copiedAvailabilityWithIntroduction: "Availability + introduction copied",
    copyAllAvailability: "Copy all availability",
    copiedAllAvailability: "All availability copied",
    copyAllAvailabilityWithIntroduction: "Copy all availability + introductions",
    copiedAllAvailabilityWithIntroduction: "All availability + introductions copied",
    noAvailability: "No availability",
    noAvailabilityToCopy: "No expert has availability to copy.",
    found: "experts formatted",
    parseError: "No expert profile beginning with #ID - Name - … was found.",
    employment: "Employment History",
    edit: "Edit",
    doneEditing: "Done editing",
    editHelp: "Screening Questions is open by default. Expand another section only when you need to correct it.",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "Number, name & title",
    introductionGroup: "Expert introduction",
    historyGroup: "Employment, availability & fee",
    number: "Number",
    name: "Name",
    company: "Company",
    titleField: "Title",
    introduction: "Expert introduction",
    screeningLabel: "Screening heading",
    question: "Question",
    answer: "Answer",
    addQa: "Add Q&A",
    removeQa: "Remove",
    history: "Employment History",
    availability: "Availability",
    location: "Location",
    fee: "Fee",
  },
  ja: {
    title: "Slack Expert Formatter",
    version: "v1.11",
    subtitle: "複数のエキスパート情報を、Slackに貼り付けやすい形式へ整えます。",
    privacy: "入力内容はブラウザ内だけで処理され、アップロードや保存はされません。",
    inputTitle: "1. エキスパート情報を貼り付け",
    inputHelp: "#1.1、#A-2など数字・英字の番号に対応し、複数名をまとめて貼り付けられます。",
    label: "エキスパート情報",
    placeholder: "ここにエキスパート情報を貼り付けてください…",
    generate: "Slack用に整形",
    clear: "すべてクリア",
    results: "2. Slackへコピー",
    resultsHelp: "Availabilityは1日1行で、日付と時間帯を赤いインラインコードで表示します。CanvasではScreening Questionsをcalloutにします。",
    empty: "整形したSlack投稿がここに表示されます。",
    copy: "Slackメッセージをコピー",
    copied: "コピーしました",
    copyAll: "Slackメッセージを全員コピー",
    copiedAll: "Slackメッセージを全員コピーしました",
    copyCanvas: "Canvas用にコピー",
    copiedCanvas: "Canvas用にコピーしました",
    copyExpertList: "Expert Listをコピー",
    copiedExpertList: "Expert Listをコピーしました",
    copyAllCanvas: "Canvas用に全員コピー",
    copyAllExpertList: "Expert Listを全員コピー",
    copyAvailability: "Availabilityをコピー",
    copiedAvailability: "Availabilityをコピーしました",
    copyAvailabilityWithIntroduction: "紹介文＋Availability",
    copiedAvailabilityWithIntroduction: "紹介文＋Availabilityをコピーしました",
    copyAllAvailability: "Availabilityを全員コピー",
    copiedAllAvailability: "Availabilityを全員コピーしました",
    copyAllAvailabilityWithIntroduction: "紹介文＋Availabilityを全員コピー",
    copiedAllAvailabilityWithIntroduction: "紹介文＋Availabilityを全員コピーしました",
    noAvailability: "Availabilityなし",
    noAvailabilityToCopy: "コピーできるAvailabilityがありません。",
    found: "名を整形",
    parseError: "#番号 - Name - … で始まるエキスパート情報が見つかりませんでした。",
    employment: "Employment History",
    edit: "編集",
    doneEditing: "編集を完了",
    editHelp: "Screening Questionsは最初から開いています。修正が必要な項目だけ展開してください。",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "番号・名前・タイトル",
    introductionGroup: "エキスパート紹介",
    historyGroup: "経歴・Availability・Fee",
    number: "番号",
    name: "名前",
    company: "Company",
    titleField: "タイトル",
    introduction: "エキスパート紹介",
    screeningLabel: "Screening見出し",
    question: "質問",
    answer: "回答",
    addQa: "Q&Aを追加",
    removeQa: "削除",
    history: "Employment History",
    availability: "Availability",
    location: "所在地",
    fee: "Fee",
  },
  zh: {
    title: "Slack Expert Formatter",
    version: "v1.11",
    subtitle: "将多位专家信息整理成可直接复制到 Slack 的格式。",
    privacy: "所有内容只在浏览器中处理，不会上传或保存。",
    inputTitle: "1. 粘贴专家信息",
    inputHelp: "支持 #1.1、#A-2 等数字或字母编号，并可一次粘贴多位专家。",
    label: "专家信息",
    placeholder: "在这里粘贴专家信息…",
    generate: "生成 Slack 内容",
    clear: "全部清除",
    results: "2. 复制到 Slack",
    resultsHelp: "Availability 每个日期一行，日期和时间使用红色行内代码格式。Canvas 复制将 Screening Questions 放入 callout。",
    empty: "生成后的 Slack 内容会显示在这里。",
    copy: "复制 Slack 消息",
    copied: "已复制",
    copyAll: "复制全部 Slack 消息",
    copiedAll: "已复制全部 Slack 消息",
    copyCanvas: "复制 Canvas",
    copiedCanvas: "Canvas 内容已复制",
    copyExpertList: "复制专家名单",
    copiedExpertList: "专家名单已复制",
    copyAllCanvas: "复制全部 Canvas 内容",
    copyAllExpertList: "复制全部专家名单",
    copyAvailability: "复制 Availability",
    copiedAvailability: "Availability 已复制",
    copyAvailabilityWithIntroduction: "介绍＋Availability",
    copiedAvailabilityWithIntroduction: "介绍＋Availability 已复制",
    copyAllAvailability: "复制全部 Availability",
    copiedAllAvailability: "全部 Availability 已复制",
    copyAllAvailabilityWithIntroduction: "复制全部介绍＋Availability",
    copiedAllAvailabilityWithIntroduction: "全部介绍＋Availability 已复制",
    noAvailability: "无 Availability",
    noAvailabilityToCopy: "没有可复制的 Availability。",
    found: "位专家已生成",
    parseError: "没有找到以 #编号 - Name - … 开头的专家信息。",
    employment: "Employment History",
    edit: "编辑",
    doneEditing: "完成编辑",
    editHelp: "Screening Questions 默认展开，其他内容只在需要修改时展开即可。",
    screeningEditorLabel: "Screening Questions",
    basicFieldsGroup: "编号、姓名与 Title",
    introductionGroup: "专家介绍",
    historyGroup: "经历、Availability 与 Fee",
    number: "编号",
    name: "姓名",
    company: "Company",
    titleField: "Title",
    introduction: "专家介绍",
    screeningLabel: "Screening 标题",
    question: "问题",
    answer: "答案",
    addQa: "添加 Q&A",
    removeQa: "删除",
    history: "Employment History",
    availability: "Availability",
    location: "所在地",
    fee: "Fee",
  },
} as const;

function findExistingMatch(
  latest: ExpertRecord,
  existing: ExpertRecord[],
  usedIds: Set<string>,
) {
  const available = existing.filter((record) => !usedIds.has(record.id));
  const latestName = personKey(latest.name);
  const latestCompany = companyKey(latest.company);
  const latestNumber = comparableText(latest.number);

  const exact = available.find(
    (record) =>
      latestName &&
      latestCompany &&
      personKey(record.name) === latestName &&
      companyKey(record.company) === latestCompany,
  );
  if (exact) return { record: exact, matchedBy: "name-company" as const };

  const sameName = available.filter(
    (record) => latestName && personKey(record.name) === latestName,
  );
  if (sameName.length === 1) {
    return { record: sameName[0], matchedBy: "name" as const };
  }

  const sameNumber = available.filter(
    (record) => latestNumber && comparableText(record.number) === latestNumber,
  );
  if (sameNumber.length === 1) {
    return { record: sameNumber[0], matchedBy: "number" as const };
  }

  return null;
}

function compareWithExisting(
  latestRecords: ExpertRecord[],
  existingRecords: ExpertRecord[],
  defaultSheetName: string,
) {
  const usedExistingIds = new Set<string>();
  const mergedRecords = existingRecords.map((record) => ({
    ...record,
    sheetNames: getRecordSheetNames(record),
  }));
  const comparisons: ComparisonItem[] = [];

  latestRecords.forEach((latest) => {
    const match = findExistingMatch(latest, existingRecords, usedExistingIds);
    if (!match) {
      const newRecord = {
        ...latest,
        sheetName: defaultSheetName || "Expert List",
        sheetNames: [defaultSheetName || "Expert List"],
      };
      newRecord.warnings = calculateWarnings(newRecord);
      mergedRecords.push(newRecord);
      comparisons.push({
        id: `comparison-${latest.id}`,
        status: "new",
        latest: newRecord,
        existingId: "",
        changes: [],
        matchedBy: "new",
      });
      return;
    }

    usedExistingIds.add(match.record.id);
    const changes: ComparisonChange[] = DATA_FIELDS.flatMap((field) => {
      const oldValue = match.record[field];
      const newValue = latest[field];
      if (!newValue || comparableText(oldValue) === comparableText(newValue)) return [];
      return [{ field, oldValue, newValue, useLatest: true }];
    });

    const mergedIndex = mergedRecords.findIndex(
      (record) => record.id === match.record.id,
    );
    if (mergedIndex >= 0 && changes.length) {
      const merged = { ...mergedRecords[mergedIndex] };
      changes.forEach((change) => {
        merged[change.field] = change.newValue;
      });
      merged.warnings = calculateWarnings(merged);
      mergedRecords[mergedIndex] = merged;
    }

    comparisons.push({
      id: `comparison-${latest.id}`,
      status: changes.length ? "changed" : "unchanged",
      latest: {
        ...latest,
        sheetName: match.record.sheetName,
        sheetNames: getRecordSheetNames(match.record),
      },
      existingId: match.record.id,
      changes,
      matchedBy: match.matchedBy,
    });
  });

  return {
    comparisons,
    mergedRecords,
    retainedCount: existingRecords.length - usedExistingIds.size,
  };
}

function safeFileName(value: string) {
  const clean = value.trim().replace(/[\\/:*?"<>|]+/g, "-");
  if (!clean) return "Expert_List.xlsx";
  return clean.toLowerCase().endsWith(".xlsx") ? clean : `${clean}.xlsx`;
}

function safeSheetName(value: string, fallback = "Expert List") {
  const clean = value
    .trim()
    .replace(/[\\/:*?\[\]]+/g, "-")
    .replace(/^'+|'+$/g, "")
    .trim();
  return (clean || fallback).slice(0, 31).trim();
}

function excelColumnLetter(columnNumber: number) {
  let value = columnNumber;
  let result = "";
  while (value > 0) {
    value -= 1;
    result = String.fromCharCode(65 + (value % 26)) + result;
    value = Math.floor(value / 26);
  }
  return result;
}

function uniqueSheetName(value: string, used: Set<string>) {
  const base = safeSheetName(value);
  let candidate = base;
  let count = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${count})`;
    candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    count += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function getRecordSheetNames(record: ExpertRecord) {
  const names = (record.sheetNames?.length
    ? record.sheetNames
    : [record.sheetName || "Expert List"]
  )
    .map((name) => name.trim())
    .filter(Boolean);
  return [...new Set(names.length ? names : ["Expert List"])];
}

function consolidateImportedRecords(records: ExpertRecord[]) {
  const consolidated: ExpertRecord[] = [];

  records.forEach((record) => {
    const recordNameKey = personKey(record.name);
    const recordCompanyKey = companyKey(record.company);
    const match = consolidated.find(
      (candidate) =>
        (record.stableId && candidate.stableId === record.stableId) ||
        (recordNameKey &&
          recordCompanyKey &&
          personKey(candidate.name) === recordNameKey &&
          companyKey(candidate.company) === recordCompanyKey),
    );
    if (!match) {
      consolidated.push({
        ...record,
        sheetNames: getRecordSheetNames(record),
      });
      return;
    }

    match.sheetNames = [
      ...new Set([...getRecordSheetNames(match), ...getRecordSheetNames(record)]),
    ];
    match.sheetName = match.sheetNames[0] || match.sheetName;
  });

  return consolidated;
}

function groupRecordsForSheets(
  records: ExpertRecord[],
  sheetMode: SheetMode,
  singleSheetName: string,
  customSheets: string[] = [],
) {
  if (sheetMode === "single") {
    return [{ name: singleSheetName || "Expert List", records }];
  }

  if (sheetMode === "perExpert") {
    return records.map((record, index) => ({
      name: `${record.number || `#${index + 1}`} ${record.name || "Expert"}`,
      records: [record],
    }));
  }

  const grouped = new Map<string, ExpertRecord[]>();
  customSheets.forEach((name) => grouped.set(name, []));
  records.forEach((record) => {
    getRecordSheetNames(record).forEach((name) => {
      grouped.set(name, [...(grouped.get(name) ?? []), record]);
    });
  });
  return [...grouped.entries()]
    .filter(([, groupedRecords]) => groupedRecords.length > 0)
    .map(([name, groupedRecords]) => ({
      name,
      records: groupedRecords,
    }));
}

function estimatedRowHeight(values: string[]) {
  const longest = Math.max(...values.map((value) => value.length), 0);
  return Math.min(300, Math.max(72, 60 + Math.ceil(longest / 150) * 15));
}

function finalRecordChanges(
  oldRecord: ExpertRecord,
  finalRecord: ExpertRecord,
): UpdateSummaryChange[] {
  const fields = [...DATA_FIELDS, "sheetName"] as const;
  return fields.flatMap((field) => {
    const oldValue =
      field === "sheetName"
        ? getRecordSheetNames(oldRecord).join(" / ")
        : oldRecord[field];
    const newValue =
      field === "sheetName"
        ? getRecordSheetNames(finalRecord).join(" / ")
        : finalRecord[field];
    if (comparableText(oldValue) === comparableText(newValue)) return [];
    return [{ field, oldValue, newValue }];
  });
}

function buildUpdateSummaryEntries(
  records: ExpertRecord[],
  existingRecords: ExpertRecord[],
  comparisonItems: ComparisonItem[],
) {
  const entries: UpdateSummaryEntry[] = [];
  const finalById = new Map(records.map((record) => [record.id, record]));
  const finalByStableId = new Map(
    records.map((record) => [record.stableId, record]),
  );
  const existingById = new Map(
    existingRecords.map((record) => [record.id, record]),
  );
  const matchedExistingIds = new Set<string>();

  comparisonItems.forEach((item) => {
    if (!item.existingId) {
      const finalRecord =
        finalById.get(item.latest.id) ??
        finalByStableId.get(item.latest.stableId);
      if (!finalRecord) return;
      entries.push({
        status: "new",
        number: finalRecord.number,
        name: finalRecord.name,
        company: finalRecord.company,
        changes: [],
      });
      return;
    }

    matchedExistingIds.add(item.existingId);
    const oldRecord = existingById.get(item.existingId);
    if (!oldRecord) return;
    const finalRecord = finalById.get(item.existingId);
    if (!finalRecord) {
      entries.push({
        status: "removed",
        number: oldRecord.number,
        name: oldRecord.name,
        company: oldRecord.company,
        changes: [],
      });
      return;
    }

    const changes = finalRecordChanges(oldRecord, finalRecord);
    entries.push({
      status: changes.length ? "updated" : "unchanged",
      number: finalRecord.number,
      name: finalRecord.name,
      company: finalRecord.company,
      changes,
    });
  });

  existingRecords.forEach((oldRecord) => {
    if (matchedExistingIds.has(oldRecord.id)) return;
    const finalRecord = finalById.get(oldRecord.id);
    if (!finalRecord) {
      entries.push({
        status: "removed",
        number: oldRecord.number,
        name: oldRecord.name,
        company: oldRecord.company,
        changes: [],
      });
      return;
    }
    const changes = finalRecordChanges(oldRecord, finalRecord);
    entries.push({
      status: changes.length ? "updated" : "retained",
      number: finalRecord.number,
      name: finalRecord.name,
      company: finalRecord.company,
      changes,
    });
  });

  return entries;
}

function updateSummaryDetails(
  entry: UpdateSummaryEntry,
  language: UpdateSummaryLanguage,
) {
  const text = updateSummaryText[language];
  if (entry.status === "new") return text.addedDetail;
  if (entry.status === "unchanged") return text.unchangedDetail;
  if (entry.status === "retained") return text.retainedDetail;
  if (entry.status === "removed") return text.removedDetail;

  const showValues = new Set<DataField | "sheetName">([
    "number",
    "name",
    "company",
    "title",
    "fee",
    "sheetName",
  ]);
  return entry.changes
    .map((change) => {
      const label = text.fields[change.field];
      if (!showValues.has(change.field)) return `${label}: ${text.updatedDetail}`;
      return `${label}: ${change.oldValue || "—"} → ${change.newValue || "—"}`;
    })
    .join("\n");
}

function ToolSwitcher({
  active,
  onSelect,
}: {
  active: ToolView;
  onSelect: (tool: ToolView) => void;
}) {
  return (
    <nav className="tool-switcher" aria-label="Taya Tool applications">
      <button
        className={active === "excel-pro" ? "is-active" : ""}
        type="button"
        title="Excel Pro"
        onClick={() => onSelect("excel-pro")}
      >
        <span className="tool-switcher-icon excel-pro">XP</span>
        <span>
          <strong>Excel Pro</strong>
          <small>Auto sheets & expert selection</small>
        </span>
      </button>
      <button
        className={active === "slack" ? "is-active" : ""}
        type="button"
        title="Slack Formatter"
        onClick={() => onSelect("slack")}
      >
        <span className="tool-switcher-icon slack">SL</span>
        <span>
          <strong>Slack Formatter</strong>
          <small>Copy-ready expert posts</small>
        </span>
      </button>
      <button
        className={active === "teams" ? "is-active" : ""}
        type="button"
        title="Teams Formatter"
        onClick={() => onSelect("teams")}
      >
        <span className="tool-switcher-icon teams">TM</span>
        <span>
          <strong>Teams Formatter</strong>
          <small>Mobile & desktop ready</small>
        </span>
      </button>
      <button
        className={active === "navi" ? "is-active" : ""}
        type="button"
        title="Taya Navi"
        onClick={() => onSelect("navi")}
      >
        <span className="tool-switcher-icon search">⌕</span>
        <span>
          <strong>Taya Navi</strong>
          <small>Taya Navi</small>
        </span>
      </button>
      <button className={active === "email" ? "is-active" : ""} type="button" title="Email Template" onClick={() => onSelect("email")}>
        <span className="tool-switcher-icon email">EM</span><span><strong>Email Template</strong><small>Angle · title · introduction</small></span>
      </button>
    </nav>
  );
}

type BreakBubble = {
  id: number;
  x: number;
  y: number;
  size: number;
  tone: "mint" | "blue" | "violet" | "peach";
  delay: number;
};

type BreakGameKind =
  | "bubbles"
  | "odd"
  | "numbers"
  | "memory"
  | "runner"
  | "snake"
  | "flappy"
  | "marbles";

type MemoryCard = {
  id: number;
  symbol: string;
};

const BREAK_BUBBLES: BreakBubble[] = [
  { id: 1, x: 8, y: 14, size: 46, tone: "mint", delay: 0 },
  { id: 2, x: 35, y: 8, size: 58, tone: "blue", delay: 0.35 },
  { id: 3, x: 70, y: 13, size: 40, tone: "peach", delay: 0.7 },
  { id: 4, x: 19, y: 43, size: 36, tone: "violet", delay: 0.5 },
  { id: 5, x: 51, y: 38, size: 48, tone: "mint", delay: 0.15 },
  { id: 6, x: 79, y: 48, size: 52, tone: "blue", delay: 0.9 },
  { id: 7, x: 5, y: 72, size: 54, tone: "peach", delay: 1.05 },
  { id: 8, x: 39, y: 72, size: 38, tone: "violet", delay: 0.25 },
  { id: 9, x: 66, y: 76, size: 45, tone: "mint", delay: 0.65 },
];

const MEMORY_SYMBOLS = ["✦", "☁", "❋"];
const RUNNER_BEST_KEY = "tayaRunnerBestMsV1";

function shuffled<T>(items: T[]) {
  const next = [...items];
  for (let index = next.length - 1; index > 0; index -= 1) {
    const swapIndex = Math.floor(Math.random() * (index + 1));
    [next[index], next[swapIndex]] = [next[swapIndex], next[index]];
  }
  return next;
}

function createMemoryCards(): MemoryCard[] {
  return shuffled([...MEMORY_SYMBOLS, ...MEMORY_SYMBOLS]).map((symbol, id) => ({ id, symbol }));
}

function randomBreakIndex(length: number) {
  return Math.floor(Math.random() * length);
}

type BreakQuiz = {
  prompt: string;
  answer: number;
};

function createBreakQuiz(): BreakQuiz {
  const quizKind = randomBreakIndex(3);

  if (quizKind === 0) {
    const first = randomBreakIndex(15) + 3;
    const second = randomBreakIndex(12) + 2;
    return { prompt: `${first} + ${second}`, answer: first + second };
  }

  if (quizKind === 1) {
    const second = randomBreakIndex(10) + 2;
    const answer = randomBreakIndex(13) + 2;
    return { prompt: `${answer + second} − ${second}`, answer };
  }

  const first = randomBreakIndex(8) + 2;
  const second = randomBreakIndex(8) + 2;
  return { prompt: `${first} × ${second}`, answer: first * second };
}

type RunnerState = {
  status: "ready" | "running" | "over";
  elapsed: number;
  playerY: number;
  velocity: number;
  obstacleX: number;
  speed: number;
  passed: number;
};

type RunnerCopy = {
  start: string;
  jump: string;
  startButton: string;
  jumpButton: string;
  gameOver: string;
  time: string;
  best: string;
  restart: string;
  level: string;
};

const INITIAL_RUNNER: RunnerState = {
  status: "ready",
  elapsed: 0,
  playerY: 0,
  velocity: 0,
  obstacleX: 112,
  speed: 37,
  passed: 0,
};

function formatRunnerTime(milliseconds: number) {
  return `${(milliseconds / 1000).toFixed(1)}s`;
}

type ArcadeLevel = 1 | 2 | 3;

function getArcadeLevel(score: number, level2At: number, level3At: number): ArcadeLevel {
  if (score >= level3At) return 3;
  if (score >= level2At) return 2;
  return 1;
}

function ArcadeLevelBadge({
  score,
  level2At,
  level3At,
  label,
}: {
  score: number;
  level2At: number;
  level3At: number;
  label: string;
}) {
  const level = getArcadeLevel(score, level2At, level3At);
  const nextLevelAt = level === 1 ? level2At : level === 2 ? level3At : null;

  return (
    <span key={level} className={`taya-arcade-level is-level-${level}`}>
      <strong>{label} {level}</strong>
      {nextLevelAt !== null && <small>{score}/{nextLevelAt}</small>}
      {nextLevelAt === null && <small>MAX</small>}
    </span>
  );
}

function jumpRunner(current: RunnerState): RunnerState {
  if (current.status !== "running" || current.playerY > 1) return current;
  return { ...current, velocity: 230 };
}

function TayaRunner({ copy }: { copy: RunnerCopy }) {
  const [runner, setRunner] = useState<RunnerState>(INITIAL_RUNNER);
  const [bestTime, setBestTime] = useState(0);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(RUNNER_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestTime(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (runner.status !== "running") return;
    let animationFrame = 0;
    let previousTime = window.performance.now();

    function tick(now: number) {
      const delta = Math.min((now - previousTime) / 1000, 0.034);
      previousTime = now;
      setRunner((current) => {
        if (current.status !== "running") return current;

        const playerY = Math.max(0, current.playerY + current.velocity * delta);
        let velocity = current.velocity - 420 * delta;
        if (playerY === 0 && velocity < 0) velocity = 0;

        let obstacleX = current.obstacleX - current.speed * delta;
        let passed = current.passed;
        const level = getArcadeLevel(current.passed, 5, 12);
        const speedCap = level === 1 ? 45 : level === 2 ? 61 : 80;
        const acceleration = level === 1 ? 0.75 : level === 2 ? 1.05 : 1.4;
        let speed = Math.min(speedCap, current.speed + delta * acceleration);
        if (obstacleX < -10) {
          obstacleX = 104 + randomBreakIndex(18);
          passed += 1;
          const nextLevel = getArcadeLevel(passed, 5, 12);
          const nextCap = nextLevel === 1 ? 45 : nextLevel === 2 ? 61 : 80;
          const speedStep = nextLevel === 1 ? 1.25 : nextLevel === 2 ? 1.7 : 2.15;
          speed = Math.min(nextCap, speed + speedStep);
        }

        const collided = obstacleX < 23 && obstacleX > 8 && playerY < 20;
        return {
          status: collided ? "over" : "running",
          elapsed: current.elapsed + delta * 1000,
          playerY,
          velocity,
          obstacleX,
          speed,
          passed,
        };
      });
      animationFrame = window.requestAnimationFrame(tick);
    }

    animationFrame = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(animationFrame);
  }, [runner.status]);

  useEffect(() => {
    if (runner.status !== "over" || runner.elapsed <= bestTime) return;
    const nextBest = runner.elapsed;
    window.localStorage.setItem(RUNNER_BEST_KEY, String(nextBest));
    const timer = window.setTimeout(() => setBestTime(nextBest), 0);
    return () => window.clearTimeout(timer);
  }, [bestTime, runner.elapsed, runner.status]);

  useEffect(() => {
    if (runner.status !== "running") return;
    function jumpFromKeyboard(event: KeyboardEvent) {
      if (event.code !== "Space" && event.code !== "ArrowUp") return;
      event.preventDefault();
      setRunner((current) => jumpRunner(current));
    }
    window.addEventListener("keydown", jumpFromKeyboard);
    return () => window.removeEventListener("keydown", jumpFromKeyboard);
  }, [runner.status]);

  function startRunner() {
    setRunner({ ...INITIAL_RUNNER, status: "running" });
  }

  function handleRunnerAction() {
    if (runner.status === "ready" || runner.status === "over") {
      startRunner();
      return;
    }
    setRunner((current) => jumpRunner(current));
  }

  return (
    <div className="taya-runner-shell">
      <button
        className={`taya-runner-stage is-${runner.status}`}
        type="button"
        aria-label={runner.status === "running" ? copy.jump : copy.start}
        onPointerDown={(event) => {
          event.preventDefault();
          handleRunnerAction();
        }}
        onClick={(event) => {
          if (event.detail === 0) handleRunnerAction();
        }}
      >
        <ArcadeLevelBadge score={runner.passed} level2At={5} level3At={12} label={copy.level} />
        <span className="taya-runner-hud">
          <span>{copy.time} <strong>{formatRunnerTime(runner.elapsed)}</strong></span>
          <span>{copy.best} <strong>{formatRunnerTime(bestTime)}</strong></span>
        </span>
        <span className="taya-runner-cloud cloud-one" aria-hidden="true">●●</span>
        <span className="taya-runner-cloud cloud-two" aria-hidden="true">●●●</span>
        <span className="taya-runner-ground" aria-hidden="true" />
        <span
          className="taya-runner-player"
          style={{ transform: `translate3d(0, -${runner.playerY}px, 0)` }}
          aria-hidden="true"
        >
          T
        </span>
        <span className="taya-runner-obstacle" style={{ left: `${runner.obstacleX}%` }} aria-hidden="true">
          <span />
        </span>
        {runner.status !== "running" && (
          <span className="taya-runner-overlay">
            <strong>{runner.status === "over" ? copy.gameOver : "TAYA RUNNER"}</strong>
            {runner.status === "over" && <em>{copy.time}: {formatRunnerTime(runner.elapsed)}</em>}
            <small>{runner.status === "over" ? copy.restart : copy.start}</small>
          </span>
        )}
        {runner.status === "running" && <span className="taya-runner-tip">{copy.jump}</span>}
      </button>
      <button className="taya-runner-jump" type="button" onClick={handleRunnerAction}>
        {runner.status === "running" ? copy.jumpButton : copy.startButton}
      </button>
    </div>
  );
}

type SnakeDirection = "up" | "down" | "left" | "right";

type SnakePoint = {
  x: number;
  y: number;
};

type SnakeState = {
  status: "ready" | "running" | "over";
  body: SnakePoint[];
  food: SnakePoint;
  direction: SnakeDirection;
  lastDirection: SnakeDirection;
  score: number;
};

type SnakeCopy = {
  start: string;
  gameOver: string;
  score: string;
  best: string;
  restart: string;
  up: string;
  down: string;
  left: string;
  right: string;
  level: string;
};

const SNAKE_WIDTH = 14;
const SNAKE_HEIGHT = 9;
const SNAKE_BEST_KEY = "tayaSnakeBestV1";

function createInitialSnake(status: SnakeState["status"] = "ready"): SnakeState {
  return {
    status,
    body: [
      { x: 5, y: 4 },
      { x: 4, y: 4 },
      { x: 3, y: 4 },
    ],
    food: { x: 10, y: 4 },
    direction: "right",
    lastDirection: "right",
    score: 0,
  };
}

function isSamePoint(first: SnakePoint, second: SnakePoint) {
  return first.x === second.x && first.y === second.y;
}

function isOppositeDirection(first: SnakeDirection, second: SnakeDirection) {
  return (
    (first === "up" && second === "down") ||
    (first === "down" && second === "up") ||
    (first === "left" && second === "right") ||
    (first === "right" && second === "left")
  );
}

function turnSnake(current: SnakeState, direction: SnakeDirection): SnakeState {
  if (current.status !== "running" || isOppositeDirection(current.lastDirection, direction)) return current;
  return { ...current, direction };
}

function createSnakeFood(body: SnakePoint[]): SnakePoint {
  for (let attempt = 0; attempt < 60; attempt += 1) {
    const point = {
      x: randomBreakIndex(SNAKE_WIDTH),
      y: randomBreakIndex(SNAKE_HEIGHT),
    };
    if (!body.some((segment) => isSamePoint(segment, point))) return point;
  }
  return { x: 0, y: 0 };
}

function advanceSnake(current: SnakeState): SnakeState {
  if (current.status !== "running") return current;
  const head = current.body[0];
  const movement = {
    up: { x: 0, y: -1 },
    down: { x: 0, y: 1 },
    left: { x: -1, y: 0 },
    right: { x: 1, y: 0 },
  }[current.direction];
  const nextHead = { x: head.x + movement.x, y: head.y + movement.y };
  const hitWall =
    nextHead.x < 0 ||
    nextHead.x >= SNAKE_WIDTH ||
    nextHead.y < 0 ||
    nextHead.y >= SNAKE_HEIGHT;
  const ateFood = isSamePoint(nextHead, current.food);
  const collisionBody = ateFood ? current.body : current.body.slice(0, -1);
  const hitSelf = collisionBody.some((segment) => isSamePoint(segment, nextHead));
  if (hitWall || hitSelf) return { ...current, status: "over" };

  const nextBody = [nextHead, ...current.body];
  if (!ateFood) nextBody.pop();
  return {
    ...current,
    body: nextBody,
    food: ateFood ? createSnakeFood(nextBody) : current.food,
    lastDirection: current.direction,
    score: current.score + (ateFood ? 1 : 0),
  };
}

function TayaSnake({ copy }: { copy: SnakeCopy }) {
  const [game, setGame] = useState<SnakeState>(() => createInitialSnake());
  const [bestScore, setBestScore] = useState(0);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(SNAKE_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestScore(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (game.status !== "running") return;
    const level = getArcadeLevel(game.score, 4, 8);
    const delay =
      level === 1
        ? Math.max(145, 170 - game.score * 6)
        : level === 2
          ? Math.max(105, 128 - (game.score - 4) * 5)
          : Math.max(68, 92 - (game.score - 8) * 3);
    const timer = window.setInterval(() => setGame((current) => advanceSnake(current)), delay);
    return () => window.clearInterval(timer);
  }, [game.score, game.status]);

  useEffect(() => {
    if (game.status !== "over" || game.score <= bestScore) return;
    window.localStorage.setItem(SNAKE_BEST_KEY, String(game.score));
    const timer = window.setTimeout(() => setBestScore(game.score), 0);
    return () => window.clearTimeout(timer);
  }, [bestScore, game.score, game.status]);

  useEffect(() => {
    function controlSnake(event: KeyboardEvent) {
      const directionByKey: Record<string, SnakeDirection | undefined> = {
        ArrowUp: "up",
        KeyW: "up",
        ArrowDown: "down",
        KeyS: "down",
        ArrowLeft: "left",
        KeyA: "left",
        ArrowRight: "right",
        KeyD: "right",
      };
      const direction = directionByKey[event.code];
      if (!direction) return;
      event.preventDefault();
      setGame((current) => turnSnake(current, direction));
    }
    window.addEventListener("keydown", controlSnake);
    return () => window.removeEventListener("keydown", controlSnake);
  }, []);

  function startSnake() {
    setGame(createInitialSnake("running"));
  }

  return (
    <div className="taya-snake-shell">
      <div className="taya-snake-hud">
        <ArcadeLevelBadge score={game.score} level2At={4} level3At={8} label={copy.level} />
        <span>{copy.score} <strong>{game.score}</strong></span>
        <span>{copy.best} <strong>{bestScore}</strong></span>
      </div>
      <div className="taya-snake-board" role="img" aria-label={`${copy.score}: ${game.score}`}>
        {Array.from({ length: SNAKE_WIDTH * SNAKE_HEIGHT }, (_, index) => {
          const point = { x: index % SNAKE_WIDTH, y: Math.floor(index / SNAKE_WIDTH) };
          const bodyIndex = game.body.findIndex((segment) => isSamePoint(segment, point));
          const hasFood = isSamePoint(game.food, point);
          return (
            <span
              key={index}
              className={`${bodyIndex === 0 ? "is-head" : bodyIndex > 0 ? "is-body" : ""} ${hasFood ? "is-food" : ""}`}
              aria-hidden="true"
            />
          );
        })}
        {game.status !== "running" && (
          <div className="taya-snake-overlay">
            <strong>{game.status === "over" ? copy.gameOver : "TAYA SNAKE"}</strong>
            {game.status === "over" && <em>{copy.score}: {game.score}</em>}
            <button type="button" onClick={startSnake}>
              {game.status === "over" ? copy.restart : copy.start}
            </button>
          </div>
        )}
      </div>
      <div className="taya-snake-controls" aria-label="Snake controls">
        <button className="is-up" type="button" aria-label={copy.up} onClick={() => setGame((current) => turnSnake(current, "up"))}>↑</button>
        <button className="is-left" type="button" aria-label={copy.left} onClick={() => setGame((current) => turnSnake(current, "left"))}>←</button>
        <button className="is-down" type="button" aria-label={copy.down} onClick={() => setGame((current) => turnSnake(current, "down"))}>↓</button>
        <button className="is-right" type="button" aria-label={copy.right} onClick={() => setGame((current) => turnSnake(current, "right"))}>→</button>
      </div>
    </div>
  );
}

type FlappyState = {
  status: "ready" | "running" | "over";
  birdY: number;
  velocity: number;
  pipeX: number;
  gapY: number;
  score: number;
};

type FlappyCopy = {
  start: string;
  startButton: string;
  gameOver: string;
  score: string;
  best: string;
  restart: string;
  flap: string;
  level: string;
};

const FLAPPY_BEST_KEY = "tayaFlappyBestV1";
const INITIAL_FLAPPY: FlappyState = {
  status: "ready",
  birdY: 45,
  velocity: 0,
  pipeX: 108,
  gapY: 48,
  score: 0,
};

function flapBird(current: FlappyState): FlappyState {
  if (current.status !== "running") return current;
  return { ...current, velocity: -29 };
}

function TayaFlappy({ copy }: { copy: FlappyCopy }) {
  const [game, setGame] = useState<FlappyState>(INITIAL_FLAPPY);
  const [bestScore, setBestScore] = useState(0);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(FLAPPY_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestScore(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (game.status !== "running") return;
    let animationFrame = 0;
    let previousTime = window.performance.now();

    function tick(now: number) {
      const delta = Math.min((now - previousTime) / 1000, 0.034);
      previousTime = now;
      setGame((current) => {
        if (current.status !== "running") return current;

        const nextVelocity = current.velocity + 73 * delta;
        const birdY = current.birdY + nextVelocity * delta;
        const level = getArcadeLevel(current.score, 4, 8);
        const pipeSpeed =
          level === 1
            ? 24 + current.score * 0.75
            : level === 2
              ? 31 + (current.score - 4) * 0.85
              : Math.min(46, 39 + (current.score - 8) * 0.7);
        let pipeX = current.pipeX - pipeSpeed * delta;
        let gapY = current.gapY;
        let score = current.score;

        if (pipeX < -16) {
          pipeX = 108;
          gapY = 31 + randomBreakIndex(38);
          score += 1;
        }

        const gapSize = level === 1 ? 35 : level === 2 ? 29 : 24;
        const pipeNearBird = pipeX < 31 && pipeX > 17;
        const gapTop = gapY - gapSize / 2;
        const gapBottom = gapY + gapSize / 2;
        const hitPipe = pipeNearBird && (birdY < gapTop || birdY + 7 > gapBottom);
        const hitEdge = birdY < 0 || birdY > 91;

        return {
          status: hitPipe || hitEdge ? "over" : "running",
          birdY,
          velocity: nextVelocity,
          pipeX,
          gapY,
          score,
        };
      });
      animationFrame = window.requestAnimationFrame(tick);
    }

    animationFrame = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(animationFrame);
  }, [game.status]);

  useEffect(() => {
    if (game.status !== "over" || game.score <= bestScore) return;
    window.localStorage.setItem(FLAPPY_BEST_KEY, String(game.score));
    const timer = window.setTimeout(() => setBestScore(game.score), 0);
    return () => window.clearTimeout(timer);
  }, [bestScore, game.score, game.status]);

  useEffect(() => {
    if (game.status !== "running") return;
    function flapFromKeyboard(event: KeyboardEvent) {
      if (event.code !== "Space" && event.code !== "ArrowUp") return;
      event.preventDefault();
      setGame((current) => flapBird(current));
    }
    window.addEventListener("keydown", flapFromKeyboard);
    return () => window.removeEventListener("keydown", flapFromKeyboard);
  }, [game.status]);

  function startFlappy() {
    setGame({ ...INITIAL_FLAPPY, status: "running" });
  }

  function handleFlappyAction() {
    if (game.status !== "running") {
      startFlappy();
      return;
    }
    setGame((current) => flapBird(current));
  }

  const flappyLevel = getArcadeLevel(game.score, 4, 8);
  const visibleGapSize = flappyLevel === 1 ? 35 : flappyLevel === 2 ? 29 : 24;
  const gapTop = Math.max(8, game.gapY - visibleGapSize / 2);
  const gapBottom = Math.min(92, game.gapY + visibleGapSize / 2);

  return (
    <div className="taya-flappy-shell">
      <button
        className={`taya-flappy-stage is-${game.status}`}
        type="button"
        aria-label={game.status === "running" ? copy.flap : copy.start}
        onPointerDown={(event) => {
          event.preventDefault();
          handleFlappyAction();
        }}
        onClick={(event) => {
          if (event.detail === 0) handleFlappyAction();
        }}
      >
        <ArcadeLevelBadge score={game.score} level2At={4} level3At={8} label={copy.level} />
        <span className="taya-arcade-hud">
          <span>{copy.score} <strong>{game.score}</strong></span>
          <span>{copy.best} <strong>{bestScore}</strong></span>
        </span>
        <span className="taya-flappy-cloud cloud-one" aria-hidden="true">●●</span>
        <span className="taya-flappy-cloud cloud-two" aria-hidden="true">●●●</span>
        <span
          className="taya-flappy-bird"
          style={{ top: `${game.birdY}%`, transform: `rotate(${Math.max(-22, Math.min(34, game.velocity * 0.75))}deg)` }}
          aria-hidden="true"
        >
          T
        </span>
        <span className="taya-flappy-pipe is-top" style={{ left: `${game.pipeX}%`, height: `${gapTop}%` }} aria-hidden="true" />
        <span className="taya-flappy-pipe is-bottom" style={{ left: `${game.pipeX}%`, top: `${gapBottom}%` }} aria-hidden="true" />
        <span className="taya-flappy-ground" aria-hidden="true" />
        {game.status !== "running" && (
          <span className="taya-arcade-overlay">
            <strong>{game.status === "over" ? copy.gameOver : "TAYA FLAPPY"}</strong>
            {game.status === "over" && <em>{copy.score}: {game.score}</em>}
            <small>{game.status === "over" ? copy.restart : copy.start}</small>
          </span>
        )}
      </button>
      <button className="taya-arcade-action" type="button" onClick={handleFlappyAction}>
        {game.status === "running" ? copy.flap : copy.startButton}
      </button>
    </div>
  );
}

type MetroAction = "run" | "jump" | "slide";
type MetroObstacleKind = "train" | "barrier" | "gate";

type MetroObstacle = {
  id: number;
  lane: 0 | 1 | 2;
  y: number;
  kind: MetroObstacleKind;
};

type MetroState = {
  status: "ready" | "running" | "over";
  lane: 0 | 1 | 2;
  action: MetroAction;
  actionUntil: number;
  obstacles: MetroObstacle[];
  spawnIn: number;
  nextObstacleId: number;
  score: number;
};

type MetroCopy = {
  start: string;
  gameOver: string;
  score: string;
  best: string;
  restart: string;
  left: string;
  right: string;
  jump: string;
  slide: string;
  jumpLabel: string;
  slideLabel: string;
  switchLabel: string;
  nextLabel: string;
  level: string;
};

const METRO_BEST_KEY = "tayaMetroBestV1";
const METRO_LEVEL_2_SCORE = 5;
const METRO_LEVEL_3_SCORE = 12;

function metroObstacleKinds(level: ArcadeLevel): MetroObstacleKind[] {
  if (level === 1) return ["barrier", "gate", "train"];
  if (level === 2) return ["barrier", "gate", "train", "train"];
  return ["train", "barrier", "gate", "train", "gate"];
}

function createMetroWave(score: number, nextObstacleId: number) {
  const level = getArcadeLevel(score, METRO_LEVEL_2_SCORE, METRO_LEVEL_3_SCORE);
  const doubleWaveChance = level === 1 ? 0 : level === 2 ? 0.26 : 0.54;
  const obstacleCount = Math.random() < doubleWaveChance ? 2 : 1;
  const lanes = shuffled([0, 1, 2] as Array<0 | 1 | 2>).slice(0, obstacleCount);
  const kinds = metroObstacleKinds(level);
  const obstacles = lanes.map((lane, index) => ({
    id: nextObstacleId + index,
    lane,
    y: -16,
    kind: kinds[randomBreakIndex(kinds.length)],
  }));
  return { obstacles, nextObstacleId: nextObstacleId + obstacles.length };
}

function metroSpawnDelay(level: ArcadeLevel) {
  const randomDelay = Math.random() * (level === 1 ? 0.22 : level === 2 ? 0.16 : 0.1);
  if (level === 1) return 1.46 + randomDelay;
  if (level === 2) return 0.98 + randomDelay;
  return 0.68 + randomDelay;
}

function createMetroState(status: MetroState["status"] = "ready"): MetroState {
  const firstWave = createMetroWave(0, 1);
  return {
    status,
    lane: 1,
    action: "run",
    actionUntil: 0,
    obstacles: firstWave.obstacles,
    spawnIn: 1.35,
    nextObstacleId: firstWave.nextObstacleId,
    score: 0,
  };
}

function moveMetroLane(current: MetroState, amount: -1 | 1): MetroState {
  if (current.status !== "running") return current;
  return { ...current, lane: Math.max(0, Math.min(2, current.lane + amount)) as 0 | 1 | 2 };
}

function setMetroAction(current: MetroState, action: Exclude<MetroAction, "run">): MetroState {
  if (current.status !== "running") return current;
  const duration = action === "jump" ? 720 : 590;
  return { ...current, action, actionUntil: window.performance.now() + duration };
}

function metroLanePosition(lane: number, y: number) {
  const spread = 15 + Math.max(0, Math.min(100, y)) * 0.18;
  return 50 + (lane - 1) * spread;
}

function TayaMetro({ copy }: { copy: MetroCopy }) {
  const [game, setGame] = useState<MetroState>(() => createMetroState());
  const [bestScore, setBestScore] = useState(0);
  const [swipeStart, setSwipeStart] = useState<{ x: number; y: number } | null>(null);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(METRO_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestScore(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (game.status !== "running") return;
    let animationFrame = 0;
    let previousTime = window.performance.now();

    function tick(now: number) {
      const delta = Math.min((now - previousTime) / 1000, 0.034);
      previousTime = now;
      setGame((current) => {
        if (current.status !== "running") return current;

        const level = getArcadeLevel(current.score, METRO_LEVEL_2_SCORE, METRO_LEVEL_3_SCORE);
        const speed = level === 1 ? 39 : level === 2 ? 51 : 66;
        const action = current.actionUntil > now ? current.action : "run";
        const movedObstacles = current.obstacles.map((obstacle) => ({
          ...obstacle,
          y: obstacle.y + speed * delta,
        }));
        const collided = movedObstacles.some((obstacle) => {
          const sameLane = obstacle.lane === current.lane;
          const inCollisionZone = obstacle.y >= 75 && obstacle.y <= 98;
          const avoidedByAction =
            (obstacle.kind === "barrier" && action === "jump") ||
            (obstacle.kind === "gate" && action === "slide");
          return sameLane && inCollisionZone && !avoidedByAction;
        });

        if (collided) {
          return { ...current, status: "over", action, obstacles: movedObstacles };
        }

        const passed = movedObstacles.filter((obstacle) => obstacle.y > 112).length;
        const score = current.score + passed;
        let obstacles = movedObstacles.filter((obstacle) => obstacle.y <= 112);
        let spawnIn = current.spawnIn - delta;
        let nextObstacleId = current.nextObstacleId;
        if (spawnIn <= 0) {
          const nextLevel = getArcadeLevel(score, METRO_LEVEL_2_SCORE, METRO_LEVEL_3_SCORE);
          const wave = createMetroWave(score, nextObstacleId);
          obstacles = [...obstacles, ...wave.obstacles];
          nextObstacleId = wave.nextObstacleId;
          spawnIn = metroSpawnDelay(nextLevel);
        }

        return { ...current, action, obstacles, spawnIn, nextObstacleId, score };
      });
      animationFrame = window.requestAnimationFrame(tick);
    }

    animationFrame = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(animationFrame);
  }, [game.status]);

  useEffect(() => {
    if (game.status !== "over" || game.score <= bestScore) return;
    window.localStorage.setItem(METRO_BEST_KEY, String(game.score));
    const timer = window.setTimeout(() => setBestScore(game.score), 0);
    return () => window.clearTimeout(timer);
  }, [bestScore, game.score, game.status]);

  useEffect(() => {
    if (game.status !== "running") return;
    function controlMetro(event: KeyboardEvent) {
      const handled = ["ArrowLeft", "KeyA", "ArrowRight", "KeyD", "ArrowUp", "KeyW", "Space", "ArrowDown", "KeyS"];
      if (!handled.includes(event.code)) return;
      event.preventDefault();
      if (event.code === "ArrowLeft" || event.code === "KeyA") {
        setGame((current) => moveMetroLane(current, -1));
      } else if (event.code === "ArrowRight" || event.code === "KeyD") {
        setGame((current) => moveMetroLane(current, 1));
      } else if (event.code === "ArrowDown" || event.code === "KeyS") {
        setGame((current) => setMetroAction(current, "slide"));
      } else {
        setGame((current) => setMetroAction(current, "jump"));
      }
    }
    window.addEventListener("keydown", controlMetro);
    return () => window.removeEventListener("keydown", controlMetro);
  }, [game.status]);

  function startMetro() {
    setGame(createMetroState("running"));
  }

  const playerLeft = metroLanePosition(game.lane, 100);
  const nextObstacle = [...game.obstacles]
    .filter((obstacle) => obstacle.y < 96)
    .sort((first, second) => second.y - first.y)[0];

  function obstacleActionLabel(kind: MetroObstacleKind) {
    if (kind === "barrier") return `↑ ${copy.jumpLabel}`;
    if (kind === "gate") return `↓ ${copy.slideLabel}`;
    return `↔ ${copy.switchLabel}`;
  }

  function handleMetroSwipe(endX: number, endY: number) {
    if (!swipeStart || game.status !== "running") {
      setSwipeStart(null);
      return;
    }
    const deltaX = endX - swipeStart.x;
    const deltaY = endY - swipeStart.y;
    setSwipeStart(null);
    if (Math.max(Math.abs(deltaX), Math.abs(deltaY)) < 24) return;
    if (Math.abs(deltaX) > Math.abs(deltaY)) {
      setGame((current) => moveMetroLane(current, deltaX < 0 ? -1 : 1));
    } else {
      setGame((current) => setMetroAction(current, deltaY < 0 ? "jump" : "slide"));
    }
  }

  return (
    <div className="taya-metro-shell">
      <ArcadeLevelBadge
        score={game.score}
        level2At={METRO_LEVEL_2_SCORE}
        level3At={METRO_LEVEL_3_SCORE}
        label={copy.level}
      />
      <div className="taya-arcade-hud">
        <span>{copy.score} <strong>{game.score}</strong></span>
        <span>{copy.best} <strong>{bestScore}</strong></span>
      </div>
      <div
        className={`taya-metro-stage is-${game.status} level-${getArcadeLevel(game.score, METRO_LEVEL_2_SCORE, METRO_LEVEL_3_SCORE)}`}
        role="application"
        aria-label="Taya Metro Rush"
        onPointerDown={(event) => setSwipeStart({ x: event.clientX, y: event.clientY })}
        onPointerUp={(event) => handleMetroSwipe(event.clientX, event.clientY)}
        onPointerCancel={() => setSwipeStart(null)}
      >
        <span className="taya-metro-skyline" aria-hidden="true" />
        <span className="taya-metro-track" aria-hidden="true">
          <i />
          <i />
          <i />
        </span>
        {nextObstacle && game.status === "running" && (
          <span className={`taya-metro-next is-${nextObstacle.kind}`}>
            <small>{copy.nextLabel}</small>
            <strong>{obstacleActionLabel(nextObstacle.kind)}</strong>
          </span>
        )}
        {game.obstacles.map((obstacle) => {
          const obstacleScale = 0.56 + Math.max(0, Math.min(116, obstacle.y + 16)) / 116 * 0.94;
          const obstacleLeft = metroLanePosition(obstacle.lane, obstacle.y);
          return (
            <span
              key={obstacle.id}
              className={`taya-metro-obstacle is-${obstacle.kind}`}
              style={{
                left: `${obstacleLeft}%`,
                top: `${obstacle.y}%`,
                transform: `translate(-50%, -50%) scale(${obstacleScale})`,
              }}
              aria-hidden="true"
            >
              {obstacle.kind === "train" ? <><b /><b /></> : obstacle.kind === "gate" ? <b /> : null}
              <em>{obstacleActionLabel(obstacle.kind)}</em>
            </span>
          );
        })}
        <span
          className={`taya-metro-player is-${game.action}`}
          style={{ left: `${playerLeft}%` }}
          aria-hidden="true"
        >
          <b>T</b>
        </span>
        {game.status !== "running" && (
          <div className="taya-arcade-overlay">
            <strong>{game.status === "over" ? copy.gameOver : "TAYA METRO RUSH"}</strong>
            {game.status === "over" && <em>{copy.score}: {game.score}</em>}
            <div className="taya-metro-instructions" aria-label="How to play">
              <span className="is-jump"><b>↑</b><small>{copy.jumpLabel}</small></span>
              <span className="is-slide"><b>↓</b><small>{copy.slideLabel}</small></span>
              <span className="is-switch"><b>↔</b><small>{copy.switchLabel}</small></span>
            </div>
            <button type="button" onClick={startMetro}>
              {game.status === "ready" ? copy.start : copy.restart}
            </button>
          </div>
        )}
      </div>
      <div className="taya-metro-controls" aria-label="Metro controls">
        <button type="button" aria-label={copy.left} onClick={() => setGame((current) => moveMetroLane(current, -1))}><b>←</b><small>{copy.switchLabel}</small></button>
        <button className="is-jump" type="button" aria-label={copy.jump} onClick={() => setGame((current) => setMetroAction(current, "jump"))}><b>↑</b><small>{copy.jumpLabel}</small></button>
        <button className="is-slide" type="button" aria-label={copy.slide} onClick={() => setGame((current) => setMetroAction(current, "slide"))}><b>↓</b><small>{copy.slideLabel}</small></button>
        <button type="button" aria-label={copy.right} onClick={() => setGame((current) => moveMetroLane(current, 1))}><b>→</b><small>{copy.switchLabel}</small></button>
      </div>
    </div>
  );
}

type StackBlock = {
  id: number;
  x: number;
  width: number;
};

type StackState = {
  status: "ready" | "running" | "over";
  blocks: StackBlock[];
  movingX: number;
  direction: 1 | -1;
  score: number;
};

type StackCopy = {
  start: string;
  gameOver: string;
  score: string;
  best: string;
  restart: string;
  drop: string;
  level: string;
};

const STACK_BEST_KEY = "tayaStackBestV1";

function createStackState(status: StackState["status"] = "ready"): StackState {
  return {
    status,
    blocks: [{ id: 0, x: 20, width: 60 }],
    movingX: 0,
    direction: 1,
    score: 0,
  };
}

function placeStackBlockState(current: StackState): StackState {
  if (current.status !== "running") return current;
  const previous = current.blocks[current.blocks.length - 1];
  const left = Math.max(previous.x, current.movingX);
  const right = Math.min(previous.x + previous.width, current.movingX + previous.width);
  const width = right - left;
  if (width <= 0.8) return { ...current, status: "over" };

  const nextScore = current.score + 1;
  const nextBlock = { id: current.blocks.length, x: left, width };
  const direction: 1 | -1 = nextScore % 2 === 0 ? 1 : -1;
  return {
    ...current,
    blocks: [...current.blocks, nextBlock],
    movingX: direction === 1 ? 0 : 100 - width,
    direction,
    score: nextScore,
  };
}

function TayaStack({ copy }: { copy: StackCopy }) {
  const [game, setGame] = useState<StackState>(() => createStackState());
  const [bestScore, setBestScore] = useState(0);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(STACK_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestScore(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (game.status !== "running") return;
    let animationFrame = 0;
    let previousTime = window.performance.now();

    function tick(now: number) {
      const delta = Math.min((now - previousTime) / 1000, 0.034);
      previousTime = now;
      setGame((current) => {
        if (current.status !== "running") return current;
        const width = current.blocks[current.blocks.length - 1].width;
        const level = getArcadeLevel(current.score, 5, 10);
        const speed =
          level === 1
            ? 27 + current.score * 1.4
            : level === 2
              ? 43 + (current.score - 5) * 1.8
              : Math.min(82, 61 + (current.score - 10) * 1.5);
        let movingX = current.movingX + current.direction * speed * delta;
        let direction = current.direction;
        if (movingX <= 0) {
          movingX = 0;
          direction = 1;
        } else if (movingX + width >= 100) {
          movingX = 100 - width;
          direction = -1;
        }
        return { ...current, movingX, direction };
      });
      animationFrame = window.requestAnimationFrame(tick);
    }

    animationFrame = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(animationFrame);
  }, [game.status]);

  useEffect(() => {
    if (game.status !== "over" || game.score <= bestScore) return;
    window.localStorage.setItem(STACK_BEST_KEY, String(game.score));
    const timer = window.setTimeout(() => setBestScore(game.score), 0);
    return () => window.clearTimeout(timer);
  }, [bestScore, game.score, game.status]);

  useEffect(() => {
    if (game.status !== "running") return;
    function dropFromKeyboard(event: KeyboardEvent) {
      if (event.code !== "Space" && event.code !== "ArrowDown") return;
      event.preventDefault();
      setGame((current) => placeStackBlockState(current));
    }
    window.addEventListener("keydown", dropFromKeyboard);
    return () => window.removeEventListener("keydown", dropFromKeyboard);
  }, [game.status]);

  function startStack() {
    setGame(createStackState("running"));
  }

  function placeStackBlock() {
    setGame((current) => placeStackBlockState(current));
  }

  function handleStackAction() {
    if (game.status !== "running") {
      startStack();
      return;
    }
    placeStackBlock();
  }

  const visibleBlocks = game.blocks.slice(-8);
  const movingWidth = game.blocks[game.blocks.length - 1].width;

  return (
    <div className="taya-stack-shell">
      <button
        className={`taya-stack-stage is-${game.status}`}
        type="button"
        aria-label={game.status === "running" ? copy.drop : copy.start}
        onPointerDown={(event) => {
          event.preventDefault();
          handleStackAction();
        }}
        onClick={(event) => {
          if (event.detail === 0) handleStackAction();
        }}
      >
        <ArcadeLevelBadge score={game.score} level2At={5} level3At={10} label={copy.level} />
        <span className="taya-arcade-hud">
          <span>{copy.score} <strong>{game.score}</strong></span>
          <span>{copy.best} <strong>{bestScore}</strong></span>
        </span>
        <span className="taya-stack-ground" aria-hidden="true" />
        <span className="taya-stack-block is-base" style={{ left: "8%", bottom: "5%", width: "84%" }} aria-hidden="true" />
        {visibleBlocks.map((block, index) => (
          <span
            key={block.id}
            className={`taya-stack-block tone-${(block.id % 4) + 1}`}
            style={{ left: `${block.x}%`, bottom: `${9 + index * 9}%`, width: `${block.width}%` }}
            aria-hidden="true"
          />
        ))}
        {game.status === "running" && (
          <span
            className={`taya-stack-block is-moving tone-${((game.blocks.length + 1) % 4) + 1}`}
            style={{ left: `${game.movingX}%`, bottom: `${9 + visibleBlocks.length * 9}%`, width: `${movingWidth}%` }}
            aria-hidden="true"
          />
        )}
        {game.status !== "running" && (
          <span className="taya-arcade-overlay">
            <strong>{game.status === "over" ? copy.gameOver : "TAYA STACK"}</strong>
            {game.status === "over" && <em>{copy.score}: {game.score}</em>}
            <small>{game.status === "over" ? copy.restart : copy.start}</small>
          </span>
        )}
      </button>
      <button className="taya-arcade-action" type="button" onClick={handleStackAction}>
        {game.status === "running" ? copy.drop : copy.start}
      </button>
    </div>
  );
}

type Game2048State = {
  status: "ready" | "running" | "over";
  board: number[];
  score: number;
};

type Game2048Copy = {
  start: string;
  gameOver: string;
  score: string;
  best: string;
  restart: string;
  up: string;
  down: string;
  left: string;
  right: string;
  level: string;
};

type Game2048Direction = "up" | "down" | "left" | "right";

const GAME_2048_SIZE = 4;
const GAME_2048_BEST_KEY = "taya2048BestV1";

function get2048SpawnValue(board: number[]) {
  const highestTile = Math.max(0, ...board);
  const level = getArcadeLevel(highestTile, 128, 512);
  const roll = Math.random();

  if (level === 3) {
    if (roll < 0.08) return 8;
    if (roll < 0.36) return 4;
    return 2;
  }
  if (level === 2) return roll < 0.24 ? 4 : 2;
  return roll < 0.1 ? 4 : 2;
}

function add2048Tile(board: number[]) {
  const emptyIndexes = board
    .map((value, index) => (value === 0 ? index : -1))
    .filter((index) => index >= 0);
  if (emptyIndexes.length === 0) return board;

  const next = [...board];
  const targetIndex = emptyIndexes[randomBreakIndex(emptyIndexes.length)];
  next[targetIndex] = get2048SpawnValue(board);
  return next;
}

function create2048State(status: Game2048State["status"] = "ready"): Game2048State {
  const emptyBoard = Array.from({ length: GAME_2048_SIZE * GAME_2048_SIZE }, () => 0);
  return {
    status,
    board: add2048Tile(add2048Tile(emptyBoard)),
    score: 0,
  };
}

function merge2048Line(line: number[]) {
  const compact = line.filter((value) => value > 0);
  const merged: number[] = [];
  let gained = 0;

  for (let index = 0; index < compact.length; index += 1) {
    if (compact[index] === compact[index + 1]) {
      const value = compact[index] * 2;
      merged.push(value);
      gained += value;
      index += 1;
    } else {
      merged.push(compact[index]);
    }
  }

  return {
    line: [...merged, ...Array.from({ length: GAME_2048_SIZE - merged.length }, () => 0)],
    gained,
  };
}

function can2048Move(board: number[]) {
  if (board.some((value) => value === 0)) return true;

  for (let row = 0; row < GAME_2048_SIZE; row += 1) {
    for (let column = 0; column < GAME_2048_SIZE; column += 1) {
      const index = row * GAME_2048_SIZE + column;
      if (column < GAME_2048_SIZE - 1 && board[index] === board[index + 1]) return true;
      if (row < GAME_2048_SIZE - 1 && board[index] === board[index + GAME_2048_SIZE]) return true;
    }
  }

  return false;
}

function move2048(current: Game2048State, direction: Game2048Direction): Game2048State {
  if (current.status !== "running") return current;
  const nextBoard = Array.from({ length: GAME_2048_SIZE * GAME_2048_SIZE }, () => 0);
  let gained = 0;

  for (let lineIndex = 0; lineIndex < GAME_2048_SIZE; lineIndex += 1) {
    const original = Array.from({ length: GAME_2048_SIZE }, (_, offset) => {
      if (direction === "left" || direction === "right") {
        return current.board[lineIndex * GAME_2048_SIZE + offset];
      }
      return current.board[offset * GAME_2048_SIZE + lineIndex];
    });
    const workingLine = direction === "right" || direction === "down" ? [...original].reverse() : original;
    const merged = merge2048Line(workingLine);
    const resultLine = direction === "right" || direction === "down" ? [...merged.line].reverse() : merged.line;
    gained += merged.gained;

    resultLine.forEach((value, offset) => {
      if (direction === "left" || direction === "right") {
        nextBoard[lineIndex * GAME_2048_SIZE + offset] = value;
      } else {
        nextBoard[offset * GAME_2048_SIZE + lineIndex] = value;
      }
    });
  }

  const moved = nextBoard.some((value, index) => value !== current.board[index]);
  if (!moved) return can2048Move(current.board) ? current : { ...current, status: "over" };

  const boardWithNewTile = add2048Tile(nextBoard);
  return {
    status: can2048Move(boardWithNewTile) ? "running" : "over",
    board: boardWithNewTile,
    score: current.score + gained,
  };
}

function Taya2048({ copy }: { copy: Game2048Copy }) {
  const [game, setGame] = useState<Game2048State>(() => create2048State());
  const [bestScore, setBestScore] = useState(0);

  useEffect(() => {
    const saved = Number(window.localStorage.getItem(GAME_2048_BEST_KEY) || 0);
    const timer = window.setTimeout(() => setBestScore(Number.isFinite(saved) ? saved : 0), 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (game.score <= bestScore) return;
    window.localStorage.setItem(GAME_2048_BEST_KEY, String(game.score));
    const timer = window.setTimeout(() => setBestScore(game.score), 0);
    return () => window.clearTimeout(timer);
  }, [bestScore, game.score]);

  useEffect(() => {
    if (game.status !== "running") return;
    function control2048(event: KeyboardEvent) {
      const directionByKey: Record<string, Game2048Direction | undefined> = {
        ArrowUp: "up",
        KeyW: "up",
        ArrowDown: "down",
        KeyS: "down",
        ArrowLeft: "left",
        KeyA: "left",
        ArrowRight: "right",
        KeyD: "right",
      };
      const direction = directionByKey[event.code];
      if (!direction) return;
      event.preventDefault();
      setGame((current) => move2048(current, direction));
    }
    window.addEventListener("keydown", control2048);
    return () => window.removeEventListener("keydown", control2048);
  }, [game.status]);

  function start2048() {
    setGame(create2048State("running"));
  }

  const highestTile = Math.max(0, ...game.board);

  return (
    <div className="taya-2048-shell">
      <ArcadeLevelBadge score={highestTile} level2At={128} level3At={512} label={copy.level} />
      <div className="taya-2048-hud">
        <span>{copy.score} <strong>{game.score}</strong></span>
        <span>{copy.best} <strong>{bestScore}</strong></span>
      </div>
      <div className="taya-2048-board" role="img" aria-label={`${copy.score}: ${game.score}`}>
        {game.board.map((value, index) => (
          <span
            key={index}
            className={`taya-2048-tile ${value > 0 ? `tile-${Math.min(11, Math.log2(value))}` : "is-empty"}`}
            aria-hidden="true"
          >
            {value || ""}
          </span>
        ))}
        {game.status !== "running" && (
          <div className="taya-2048-overlay">
            <strong>{game.status === "over" ? copy.gameOver : "TAYA 2048"}</strong>
            {game.status === "over" && <em>{copy.score}: {game.score}</em>}
            <button type="button" onClick={start2048}>
              {game.status === "over" ? copy.restart : copy.start}
            </button>
          </div>
        )}
      </div>
      <div className="taya-2048-controls" aria-label="2048 controls">
        <button className="is-up" type="button" aria-label={copy.up} onClick={() => setGame((current) => move2048(current, "up"))}>↑</button>
        <button className="is-left" type="button" aria-label={copy.left} onClick={() => setGame((current) => move2048(current, "left"))}>←</button>
        <button className="is-down" type="button" aria-label={copy.down} onClick={() => setGame((current) => move2048(current, "down"))}>↓</button>
        <button className="is-right" type="button" aria-label={copy.right} onClick={() => setGame((current) => move2048(current, "right"))}>→</button>
      </div>
    </div>
  );
}

type GomokuStone = 0 | 1 | 2;
type GomokuWinner = GomokuStone | 3;
type GomokuRole = "host" | "guest";
type GomokuConnectionStatus =
  | "idle"
  | "preparing"
  | "waiting"
  | "connecting"
  | "connected"
  | "error";

type GomokuCopy = {
  choose: string;
  host: string;
  hostHelp: string;
  guest: string;
  guestHelp: string;
  sameWifi: string;
  noServer: string;
  createCode: string;
  hostCode: string;
  hostCodeHelp: string;
  replyCode: string;
  replyCodeHelp: string;
  pasteHost: string;
  makeReply: string;
  pasteReply: string;
  connect: string;
  copy: string;
  copied: string;
  waiting: string;
  connecting: string;
  connected: string;
  disconnected: string;
  invalidCode: string;
  black: string;
  white: string;
  yourStone: string;
  yourTurn: string;
  theirTurn: string;
  blackWins: string;
  whiteWins: string;
  draw: string;
  newRound: string;
  leave: string;
  back: string;
};

type GomokuWireMessage =
  | { type: "move"; index: number }
  | { type: "reset" };

const GOMOKU_SIZE = 15;
const GOMOKU_CELLS = GOMOKU_SIZE * GOMOKU_SIZE;

function createGomokuRoomCode() {
  const randomValue = new Uint32Array(1);
  globalThis.crypto.getRandomValues(randomValue);
  return String(100000 + (randomValue[0] % 900000));
}

function createGomokuBoard(): GomokuStone[] {
  return Array.from({ length: GOMOKU_CELLS }, () => 0 as GomokuStone);
}

function findGomokuLine(board: GomokuStone[], index: number, stone: GomokuStone) {
  if (!stone) return [] as number[];
  const row = Math.floor(index / GOMOKU_SIZE);
  const column = index % GOMOKU_SIZE;
  const directions = [
    [0, 1],
    [1, 0],
    [1, 1],
    [1, -1],
  ] as const;

  for (const [rowStep, columnStep] of directions) {
    const line = [index];
    for (const sign of [-1, 1] as const) {
      let nextRow = row + rowStep * sign;
      let nextColumn = column + columnStep * sign;
      while (
        nextRow >= 0 &&
        nextRow < GOMOKU_SIZE &&
        nextColumn >= 0 &&
        nextColumn < GOMOKU_SIZE
      ) {
        const nextIndex = nextRow * GOMOKU_SIZE + nextColumn;
        if (board[nextIndex] !== stone) break;
        if (sign < 0) line.unshift(nextIndex);
        else line.push(nextIndex);
        nextRow += rowStep * sign;
        nextColumn += columnStep * sign;
      }
    }
    if (line.length >= 5) return line;
  }

  return [] as number[];
}

function TayaGomoku({ copy }: { copy: GomokuCopy }) {
  const [role, setRole] = useState<GomokuRole | null>(null);
  const [status, setStatus] = useState<GomokuConnectionStatus>("idle");
  const [roomCode, setRoomCode] = useState("");
  const [joinCode, setJoinCode] = useState("");
  const [copied, setCopied] = useState(false);
  const [error, setError] = useState("");
  const [board, setBoard] = useState<GomokuStone[]>(() => createGomokuBoard());
  const [turn, setTurn] = useState<1 | 2>(1);
  const [winner, setWinner] = useState<GomokuWinner>(0);
  const [winningLine, setWinningLine] = useState<number[]>([]);
  const peerRef = useRef<PeerInstance | null>(null);
  const connectionRef = useRef<DataConnection | null>(null);
  const connectionTimerRef = useRef<number | null>(null);
  const roleRef = useRef<GomokuRole | null>(null);
  const boardRef = useRef<GomokuStone[]>(board);
  const turnRef = useRef<1 | 2>(turn);
  const winnerRef = useRef<GomokuWinner>(winner);

  function updateRole(nextRole: GomokuRole | null) {
    roleRef.current = nextRole;
    setRole(nextRole);
  }

  function setBoardState(nextBoard: GomokuStone[]) {
    boardRef.current = nextBoard;
    setBoard(nextBoard);
  }

  function setTurnState(nextTurn: 1 | 2) {
    turnRef.current = nextTurn;
    setTurn(nextTurn);
  }

  function setWinnerState(nextWinner: GomokuWinner, line: number[] = []) {
    winnerRef.current = nextWinner;
    setWinner(nextWinner);
    setWinningLine(line);
  }

  function closeGomokuPeer() {
    if (connectionTimerRef.current) window.clearTimeout(connectionTimerRef.current);
    connectionTimerRef.current = null;
    connectionRef.current?.close();
    peerRef.current?.destroy();
    connectionRef.current = null;
    peerRef.current = null;
  }

  function resetBoard(send = false) {
    setBoardState(createGomokuBoard());
    setTurnState(1);
    setWinnerState(0);
    if (send && connectionRef.current?.open) {
      connectionRef.current.send({ type: "reset" } satisfies GomokuWireMessage);
    }
  }

  function applyMove(index: number, stone: 1 | 2, send = false) {
    if (
      index < 0 ||
      index >= GOMOKU_CELLS ||
      winnerRef.current ||
      turnRef.current !== stone ||
      boardRef.current[index]
    ) return;

    const nextBoard = [...boardRef.current];
    nextBoard[index] = stone;
    setBoardState(nextBoard);
    const line = findGomokuLine(nextBoard, index, stone);
    if (line.length >= 5) {
      setWinnerState(stone, line);
    } else if (nextBoard.every(Boolean)) {
      setWinnerState(3);
    } else {
      setTurnState(stone === 1 ? 2 : 1);
    }

    if (send && connectionRef.current?.open) {
      connectionRef.current.send({ type: "move", index } satisfies GomokuWireMessage);
    }
  }

  function handleGomokuMessage(payload: unknown) {
    try {
      const message = (typeof payload === "string" ? JSON.parse(payload) : payload) as GomokuWireMessage;
      if (message.type === "reset") {
        resetBoard(false);
        return;
      }
      if (message.type === "move") {
        const remoteStone: 1 | 2 = roleRef.current === "host" ? 2 : 1;
        applyMove(message.index, remoteStone, false);
      }
    } catch {
      setError(copy.invalidCode);
    }
  }

  function installGomokuConnection(connection: DataConnection) {
    if (connectionRef.current?.open) {
      connection.close();
      return;
    }
    connectionRef.current = connection;
    connection.on("open", () => {
      if (connectionTimerRef.current) window.clearTimeout(connectionTimerRef.current);
      connectionTimerRef.current = null;
      setStatus("connected");
      setError("");
      resetBoard(false);
    });
    connection.on("close", () => {
      if (roleRef.current) {
        setStatus("error");
        setError(copy.disconnected);
      }
    });
    connection.on("error", () => {
      setStatus("error");
      setError(copy.disconnected);
    });
    connection.on("data", (data) => handleGomokuMessage(data));
  }

  function beginConnectionTimeout() {
    if (connectionTimerRef.current) window.clearTimeout(connectionTimerRef.current);
    connectionTimerRef.current = window.setTimeout(() => {
      if (!connectionRef.current?.open) {
        setStatus("error");
        setError(copy.disconnected);
      }
    }, 15000);
  }

  async function createHostRoom(attempt = 0) {
    if (attempt > 3) {
      setStatus("error");
      setError(copy.invalidCode);
      return;
    }
    closeGomokuPeer();
    setStatus("preparing");
    setError("");
    setRoomCode("");

    try {
      const { Peer } = await import("peerjs");
      const nextCode = createGomokuRoomCode();
      const peer = new Peer(`taya-gomoku-${nextCode}`, { debug: 1 });
      peerRef.current = peer;
      peer.on("open", () => {
        setRoomCode(nextCode);
        setStatus("waiting");
      });
      peer.on("connection", (connection) => installGomokuConnection(connection));
      peer.on("error", (issue) => {
        if (issue.type === "unavailable-id") {
          void createHostRoom(attempt + 1);
          return;
        }
        setStatus("error");
        setError(issue.type === "network" ? copy.disconnected : copy.invalidCode);
      });
    } catch {
      setStatus("error");
      setError(copy.disconnected);
    }
  }

  async function joinHostRoom() {
    const normalizedCode = joinCode.replace(/\D/g, "").slice(0, 6);
    if (normalizedCode.length !== 6) {
      setStatus("error");
      setError(copy.invalidCode);
      return;
    }

    closeGomokuPeer();
    setStatus("connecting");
    setError("");

    try {
      const { Peer } = await import("peerjs");
      const peer = new Peer({ debug: 1 });
      peerRef.current = peer;
      peer.on("open", () => {
        const connection = peer.connect(`taya-gomoku-${normalizedCode}`, {
          serialization: "json",
          reliable: true,
        });
        installGomokuConnection(connection);
        beginConnectionTimeout();
      });
      peer.on("error", (issue) => {
        setStatus("error");
        setError(issue.type === "peer-unavailable" ? copy.invalidCode : copy.disconnected);
      });
    } catch {
      setStatus("error");
      setError(copy.disconnected);
    }
  }

  async function copyRoomCode() {
    try {
      await navigator.clipboard.writeText(roomCode);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1600);
    } catch {
      setError(copy.invalidCode);
    }
  }

  function chooseRole(nextRole: GomokuRole) {
    closeGomokuPeer();
    updateRole(nextRole);
    setStatus("idle");
    setRoomCode("");
    setJoinCode("");
    setCopied(false);
    setError("");
    resetBoard(false);
  }

  function leaveGomoku() {
    closeGomokuPeer();
    updateRole(null);
    setStatus("idle");
    setRoomCode("");
    setJoinCode("");
    setCopied(false);
    setError("");
    resetBoard(false);
  }

  useEffect(() => () => {
    if (connectionTimerRef.current) window.clearTimeout(connectionTimerRef.current);
    connectionRef.current?.close();
    peerRef.current?.destroy();
  }, []);

  const localStone: 1 | 2 = role === "host" ? 1 : 2;
  const canPlay = status === "connected" && !winner && turn === localStone;
  const resultText = winner === 1
    ? copy.blackWins
    : winner === 2
      ? copy.whiteWins
      : winner === 3
        ? copy.draw
        : canPlay
          ? copy.yourTurn
          : copy.theirTurn;

  if (status === "connected" && role) {
    return (
      <div className="taya-gomoku-shell is-playing">
        <div className="taya-gomoku-status">
          <span className="taya-gomoku-live"><i />{copy.connected}</span>
          <strong>{resultText}</strong>
          <span>{copy.yourStone}: <b className={`stone-label is-${localStone === 1 ? "black" : "white"}`}>{localStone === 1 ? copy.black : copy.white}</b></span>
        </div>
        <div
          className={`taya-gomoku-grid ${canPlay ? "is-my-turn" : ""}`}
          role="grid"
          aria-label="LAN Gomoku 15 by 15"
        >
          {board.map((stone, index) => (
            <button
              key={index}
              className={`${stone ? `has-stone stone-${stone}` : ""} ${winningLine.includes(index) ? "is-winning" : ""}`}
              type="button"
              role="gridcell"
              aria-label={`${Math.floor(index / GOMOKU_SIZE) + 1}, ${index % GOMOKU_SIZE + 1}`}
              disabled={!canPlay || Boolean(stone)}
              onClick={() => applyMove(index, localStone, true)}
            >
              {stone > 0 && <span aria-hidden="true" />}
            </button>
          ))}
        </div>
        <div className="taya-gomoku-actions">
          <button type="button" onClick={() => resetBoard(true)}>{copy.newRound}</button>
          <button className="is-quiet" type="button" onClick={leaveGomoku}>{copy.leave}</button>
        </div>
      </div>
    );
  }

  return (
    <div className="taya-gomoku-shell">
      <div className="taya-gomoku-badge"><span>LAN DIRECT</span><b>{copy.noServer}</b></div>

      {!role ? (
        <div className="taya-gomoku-role-view">
          <div>
            <small>{copy.sameWifi}</small>
            <h3>{copy.choose}</h3>
          </div>
          <div className="taya-gomoku-role-grid">
            <button className="is-host" type="button" onClick={() => chooseRole("host")}>
              <span className="role-stone is-black" />
              <strong>{copy.host}</strong>
              <small>{copy.hostHelp}</small>
            </button>
            <button className="is-guest" type="button" onClick={() => chooseRole("guest")}>
              <span className="role-stone is-white" />
              <strong>{copy.guest}</strong>
              <small>{copy.guestHelp}</small>
            </button>
          </div>
        </div>
      ) : (
        <div className="taya-gomoku-connect-view">
          <div className="taya-gomoku-connect-head">
            <button type="button" onClick={leaveGomoku}>← {copy.back}</button>
            <strong>{role === "host" ? copy.host : copy.guest}</strong>
            <span className={`connection-state is-${status}`}>
              {status === "preparing"
                ? "…"
                : status === "waiting"
                  ? copy.waiting
                  : status === "connecting"
                    ? copy.connecting
                    : copy.sameWifi}
            </span>
          </div>

          {role === "host" ? (
            <div className="taya-gomoku-steps">
              <section>
                <span className="step-number">1</span>
                <div>
                  <strong>{copy.createCode}</strong>
                  <small>{copy.hostCodeHelp}</small>
                </div>
                {!roomCode && (
                  <button className="step-action" type="button" onClick={() => createHostRoom()} disabled={status === "preparing"}>
                    {copy.createCode}
                  </button>
                )}
                {roomCode && (
                  <div className="taya-gomoku-room-code">
                    <strong aria-label={copy.hostCode}>{roomCode}</strong>
                    <button type="button" onClick={copyRoomCode}>
                      {copied ? copy.copied : copy.copy}
                    </button>
                  </div>
                )}
              </section>
              {roomCode && <p className="taya-gomoku-waiting"><i />{copy.waiting}</p>}
            </div>
          ) : (
            <div className="taya-gomoku-steps">
              <section>
                <span className="step-number">1</span>
                <div>
                  <strong>{copy.pasteHost}</strong>
                  <small>{copy.hostCodeHelp}</small>
                </div>
                <input
                  className="taya-gomoku-room-input"
                  value={joinCode}
                  aria-label={copy.hostCode}
                  placeholder={copy.pasteHost}
                  inputMode="numeric"
                  autoComplete="one-time-code"
                  maxLength={6}
                  onChange={(event) => setJoinCode(event.target.value.replace(/\D/g, "").slice(0, 6))}
                />
                <button className="step-action" type="button" onClick={joinHostRoom} disabled={joinCode.length !== 6 || status === "connecting"}>
                  {copy.connect}
                </button>
              </section>
            </div>
          )}
          {error && <p className="taya-gomoku-error" role="alert">{error}</p>}
        </div>
      )}
    </div>
  );
}

type MarbleTone = 0 | 1 | 2 | 3 | 4;

type MarbleShot = {
  x: number;
  y: number;
  vx: number;
  vy: number;
  tone: MarbleTone;
};

type MarbleParticle = {
  x: number;
  y: number;
  vx: number;
  vy: number;
  life: number;
  maxLife: number;
  delay: number;
  tone: MarbleTone;
};

type MarbleBurst = {
  x: number;
  y: number;
  age: number;
  delay: number;
  duration: number;
  tone: MarbleTone;
};

type MarbleFloatLabel = {
  x: number;
  y: number;
  life: number;
  maxLife: number;
  text: string;
  tone: MarbleTone;
};

type MarblePathPoint = {
  x: number;
  y: number;
  distance: number;
};

type MarbleEngine = {
  status: "ready" | "running" | "over";
  score: number;
  best: number;
  combo: number;
  level: ArcadeLevel;
  leadDistance: number;
  tones: MarbleTone[];
  nextTone: MarbleTone;
  shot: MarbleShot | null;
  particles: MarbleParticle[];
  bursts: MarbleBurst[];
  labels: MarbleFloatLabel[];
  pulse: number;
  hitStop: number;
  retreatRemaining: number;
  aimAngle: number;
  lastTime: number;
};

type MarbleGameCopy = {
  start: string;
  restart: string;
  gameOver: string;
  score: string;
  best: string;
  level: string;
  combo: string;
  next: string;
  aim: string;
};

const MARBLE_BEST_KEY = "tayaMarblesBestV1";
const MARBLE_PALETTE = ["#55e2bd", "#5c8dff", "#a976ff", "#ff6f91", "#ffc65b"] as const;

function randomMarbleTone(colorCount: number): MarbleTone {
  return Math.floor(Math.random() * colorCount) as MarbleTone;
}

function createMarbleChain(colorCount = 3, length = 30): MarbleTone[] {
  const tones: MarbleTone[] = [];
  for (let index = 0; index < length; index += 1) {
    let tone = randomMarbleTone(colorCount);
    while (
      tones.length >= 2 &&
      tones[tones.length - 1] === tone &&
      tones[tones.length - 2] === tone
    ) {
      tone = randomMarbleTone(colorCount);
    }
    tones.push(tone);
  }
  return tones;
}

function replenishMarbleChain(
  tones: MarbleTone[],
  colorCount: number,
  targetLength: number,
) {
  const next = [...tones];
  while (next.length < targetLength) {
    let tone = randomMarbleTone(colorCount);
    while (
      next.length >= 2 &&
      next[next.length - 1] === tone &&
      next[next.length - 2] === tone
    ) {
      tone = randomMarbleTone(colorCount);
    }
    next.push(tone);
  }
  return next;
}

function createMarblePath(width: number, height: number): MarblePathPoint[] {
  const points: MarblePathPoint[] = [];
  const centerX = width * 0.5;
  const centerY = height * 0.52;
  let distance = 0;

  for (let index = 0; index <= 720; index += 1) {
    const progress = index / 720;
    const angle = Math.PI * (0.98 + progress * 3.55);
    const radiusX = width * (0.55 - progress * 0.39);
    const radiusY = height * (0.43 - progress * 0.3);
    const x = centerX + Math.cos(angle) * radiusX;
    const y = centerY + Math.sin(angle) * radiusY;
    const previous = points[points.length - 1];
    if (previous) distance += Math.hypot(x - previous.x, y - previous.y);
    points.push({ x, y, distance });
  }

  return points;
}

function pointOnMarblePath(path: MarblePathPoint[], distance: number): MarblePathPoint {
  const safeDistance = Math.max(0, Math.min(path[path.length - 1].distance, distance));
  let low = 0;
  let high = path.length - 1;

  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (path[middle].distance < safeDistance) low = middle + 1;
    else high = middle;
  }

  const next = path[low];
  const previous = path[Math.max(0, low - 1)];
  const segment = Math.max(0.001, next.distance - previous.distance);
  const ratio = (safeDistance - previous.distance) / segment;
  return {
    x: previous.x + (next.x - previous.x) * ratio,
    y: previous.y + (next.y - previous.y) * ratio,
    distance: safeDistance,
  };
}

function marbleLevelForScore(score: number): ArcadeLevel {
  return getArcadeLevel(score, 260, 680);
}

function marbleColorCount(level: ArcadeLevel) {
  return level === 1 ? 3 : level === 2 ? 4 : 5;
}

function marbleSpeed(level: ArcadeLevel) {
  return level === 1 ? 22 : level === 2 ? 34 : 50;
}

function marbleChainTarget(level: ArcadeLevel) {
  return level === 1 ? 30 : level === 2 ? 36 : 43;
}

function marbleRetreatDistance(level: ArcadeLevel, removed: number, chains: number) {
  const perMarble = level === 1 ? 7.2 : level === 2 ? 5.7 : 4.4;
  const chainBonus = level === 1 ? 12 : level === 2 ? 10 : 8;
  return removed * perMarble + Math.max(0, chains - 1) * chainBonus;
}

function drawMarbleBall(
  context: CanvasRenderingContext2D,
  x: number,
  y: number,
  radius: number,
  tone: MarbleTone,
  alpha = 1,
) {
  const color = MARBLE_PALETTE[tone];
  const gradient = context.createRadialGradient(
    x - radius * 0.38,
    y - radius * 0.42,
    radius * 0.1,
    x,
    y,
    radius,
  );
  gradient.addColorStop(0, "#ffffff");
  gradient.addColorStop(0.16, color);
  gradient.addColorStop(1, "#142338");

  context.save();
  context.globalAlpha = alpha;
  context.shadowColor = color;
  context.shadowBlur = radius * 0.85;
  context.beginPath();
  context.arc(x, y, radius, 0, Math.PI * 2);
  context.fillStyle = gradient;
  context.fill();
  context.shadowBlur = 0;
  context.lineWidth = Math.max(1, radius * 0.09);
  context.strokeStyle = "rgba(255, 255, 255, 0.54)";
  context.stroke();
  context.beginPath();
  context.arc(x - radius * 0.32, y - radius * 0.34, radius * 0.19, 0, Math.PI * 2);
  context.fillStyle = "rgba(255, 255, 255, 0.72)";
  context.fill();
  context.restore();
}

function findMarbleMatch(tones: MarbleTone[], pivot: number) {
  if (pivot < 0 || pivot >= tones.length) return null;
  let start = pivot;
  let end = pivot;
  while (start > 0 && tones[start - 1] === tones[pivot]) start -= 1;
  while (end < tones.length - 1 && tones[end + 1] === tones[pivot]) end += 1;
  return end - start + 1 >= 3 ? { start, count: end - start + 1 } : null;
}

function resolveMarbleMatches(tones: MarbleTone[], insertedAt: number) {
  const next = [...tones];
  let pivot = insertedAt;
  let removed = 0;
  let chains = 0;
  const groups: Array<{ start: number; count: number; tone: MarbleTone; chain: number }> = [];

  while (next.length) {
    const match = findMarbleMatch(next, Math.max(0, Math.min(next.length - 1, pivot)));
    if (!match) break;
    const tone = next[match.start];
    groups.push({ ...match, tone, chain: chains + 1 });
    next.splice(match.start, match.count);
    removed += match.count;
    chains += 1;
    pivot = Math.max(0, match.start - 1);
  }

  return { tones: next, removed, chains, groups };
}

function TayaMarbles({ copy }: { copy: MarbleGameCopy }) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const engineRef = useRef<MarbleEngine>({
    status: "ready",
    score: 0,
    best: 0,
    combo: 0,
    level: 1,
    leadDistance: 270,
    tones: createMarbleChain(),
    nextTone: randomMarbleTone(3),
    shot: null,
    particles: [],
    bursts: [],
    labels: [],
    pulse: 0,
    hitStop: 0,
    retreatRemaining: 0,
    aimAngle: -Math.PI / 2,
    lastTime: 0,
  });
  const pathRef = useRef<MarblePathPoint[]>([]);
  const [view, setView] = useState({
    status: "ready" as MarbleEngine["status"],
    score: 0,
    best: 0,
    combo: 0,
    level: 1 as ArcadeLevel,
    nextTone: 0 as MarbleTone,
  });

  function syncMarbleView() {
    const engine = engineRef.current;
    setView({
      status: engine.status,
      score: engine.score,
      best: engine.best,
      combo: engine.combo,
      level: engine.level,
      nextTone: engine.nextTone,
    });
  }

  function startMarbles() {
    const savedBest = Number(window.localStorage.getItem(MARBLE_BEST_KEY) || 0);
    engineRef.current = {
      status: "running",
      score: 0,
      best: Number.isFinite(savedBest) ? savedBest : 0,
      combo: 0,
      level: 1,
      leadDistance: 270,
      tones: createMarbleChain(3),
      nextTone: randomMarbleTone(3),
      shot: null,
      particles: [],
      bursts: [],
      labels: [],
      pulse: 0,
      hitStop: 0,
      retreatRemaining: 0,
      aimAngle: -Math.PI / 2,
      lastTime: performance.now(),
    };
    syncMarbleView();
    canvasRef.current?.focus();
  }

  function fireMarble() {
    const canvas = canvasRef.current;
    const engine = engineRef.current;
    if (!canvas || engine.status !== "running" || engine.shot) return;
    const width = canvas.clientWidth;
    const height = canvas.clientHeight;
    const centerX = width * 0.5;
    const centerY = height * 0.52;
    const shotSpeed = engine.level === 1 ? 430 : engine.level === 2 ? 480 : 535;
    engine.shot = {
      x: centerX + Math.cos(engine.aimAngle) * 30,
      y: centerY + Math.sin(engine.aimAngle) * 30,
      vx: Math.cos(engine.aimAngle) * shotSpeed,
      vy: Math.sin(engine.aimAngle) * shotSpeed,
      tone: engine.nextTone,
    };
    engine.nextTone = randomMarbleTone(marbleColorCount(engine.level));
    syncMarbleView();
  }

  function aimMarbleAt(clientX: number, clientY: number) {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const bounds = canvas.getBoundingClientRect();
    const x = clientX - bounds.left;
    const y = clientY - bounds.top;
    engineRef.current.aimAngle = Math.atan2(
      y - canvas.clientHeight * 0.52,
      x - canvas.clientWidth * 0.5,
    );
  }

  useEffect(() => {
    const savedBest = Number(window.localStorage.getItem(MARBLE_BEST_KEY) || 0);
    if (Number.isFinite(savedBest)) {
      engineRef.current.best = savedBest;
      const timer = window.setTimeout(() => syncMarbleView(), 0);
      return () => window.clearTimeout(timer);
    }
  }, []);

  useEffect(() => {
    const canvas = canvasRef.current as HTMLCanvasElement;
    if (!canvas) return;
    const context = canvas.getContext("2d") as CanvasRenderingContext2D;
    if (!context) return;
    let frame = 0;

    function render(time: number) {
      const width = Math.max(1, canvas.clientWidth);
      const height = Math.max(1, canvas.clientHeight);
      const pixelRatio = Math.min(2, window.devicePixelRatio || 1);
      if (canvas.width !== Math.round(width * pixelRatio) || canvas.height !== Math.round(height * pixelRatio)) {
        canvas.width = Math.round(width * pixelRatio);
        canvas.height = Math.round(height * pixelRatio);
        pathRef.current = createMarblePath(width, height);
      }

      const path = pathRef.current.length ? pathRef.current : createMarblePath(width, height);
      pathRef.current = path;
      const engine = engineRef.current;
      const elapsed = engine.lastTime ? Math.min(0.034, (time - engine.lastTime) / 1000) : 0;
      engine.lastTime = time;
      const ballRadius = Math.max(10.5, Math.min(14, width / 42));
      const spacing = ballRadius * 1.92;
      const pathLength = path[path.length - 1].distance;

      if (engine.status === "running") {
        if (engine.hitStop > 0) {
          engine.hitStop = Math.max(0, engine.hitStop - elapsed);
        } else if (engine.retreatRemaining > 0) {
          const retreatStep = Math.min(
            engine.retreatRemaining,
            (125 + engine.level * 22) * elapsed,
          );
          engine.leadDistance = Math.max(95, engine.leadDistance - retreatStep);
          engine.retreatRemaining -= retreatStep;
        } else {
          engine.leadDistance += marbleSpeed(engine.level) * elapsed;
        }
        engine.pulse = Math.max(0, engine.pulse - elapsed * 2.8);

        if (engine.leadDistance >= pathLength - ballRadius) {
          engine.status = "over";
          engine.shot = null;
          syncMarbleView();
        }

        if (engine.shot) {
          engine.shot.x += engine.shot.vx * elapsed;
          engine.shot.y += engine.shot.vy * elapsed;
          let collisionIndex = -1;
          let collisionX = 0;
          let collisionY = 0;

          for (let index = 0; index < engine.tones.length; index += 1) {
            const marbleDistance = engine.leadDistance - index * spacing;
            if (marbleDistance < 0 || marbleDistance > pathLength) continue;
            const point = pointOnMarblePath(path, marbleDistance);
            if (Math.hypot(engine.shot.x - point.x, engine.shot.y - point.y) <= ballRadius * 1.72) {
              collisionIndex = index;
              collisionX = point.x;
              collisionY = point.y;
              break;
            }
          }

          if (collisionIndex >= 0) {
            const hitDistance = engine.leadDistance - collisionIndex * spacing;
            const before = pointOnMarblePath(path, hitDistance + 3);
            const after = pointOnMarblePath(path, hitDistance - 3);
            const alongTrack =
              (engine.shot.x - collisionX) * (before.x - after.x) +
              (engine.shot.y - collisionY) * (before.y - after.y);
            const insertedAt = Math.max(
              0,
              Math.min(engine.tones.length, collisionIndex + (alongTrack < 0 ? 1 : 0)),
            );
            const insertedTone = engine.shot.tone;
            const inserted = [...engine.tones];
            inserted.splice(insertedAt, 0, insertedTone);
            const resolved = resolveMarbleMatches(inserted, insertedAt);
            engine.tones = resolved.tones;
            engine.shot = null;

            if (resolved.removed > 0) {
              engine.combo = Math.max(1, engine.combo + resolved.chains);
              const scoreGain = resolved.removed * 35 + (engine.combo - 1) * 45;
              engine.score += scoreGain;
              engine.retreatRemaining += marbleRetreatDistance(
                engine.level,
                resolved.removed,
                resolved.chains,
              );
              engine.pulse = Math.min(1, 0.52 + resolved.chains * 0.2);
              engine.hitStop = Math.min(0.15, 0.065 + resolved.chains * 0.025);

              resolved.groups.forEach((group, groupIndex) => {
                const groupDelay = groupIndex * 0.14;
                const groupCenterIndex = group.start + (group.count - 1) / 2;
                const centerDistance = engine.leadDistance - groupCenterIndex * spacing;
                const centerPoint = pointOnMarblePath(path, centerDistance);

                for (let offset = 0; offset < group.count; offset += 1) {
                  const marbleDistance = engine.leadDistance - (group.start + offset) * spacing;
                  if (marbleDistance < 0 || marbleDistance > pathLength) continue;
                  const point = pointOnMarblePath(path, marbleDistance);
                  const burstDelay = groupDelay + offset * 0.028;
                  engine.bursts.push({
                    x: point.x,
                    y: point.y,
                    age: 0,
                    delay: burstDelay,
                    duration: 0.72,
                    tone: group.tone,
                  });
                  engine.particles.push(
                    ...Array.from({ length: 5 }, (_, particleIndex) => {
                      const angle = (particleIndex / 5) * Math.PI * 2 + Math.random() * 0.55;
                      const speed = 70 + Math.random() * 130;
                      const maxLife = 0.58 + Math.random() * 0.38;
                      return {
                        x: point.x,
                        y: point.y,
                        vx: Math.cos(angle) * speed,
                        vy: Math.sin(angle) * speed,
                        life: maxLife,
                        maxLife,
                        delay: burstDelay + 0.11,
                        tone: group.tone,
                      };
                    }),
                  );
                }

                engine.labels.push({
                  x: centerPoint.x,
                  y: centerPoint.y - ballRadius * 1.2,
                  life: 1.05,
                  maxLife: 1.05,
                  text: groupIndex === 0
                    ? `+${scoreGain}`
                    : `CHAIN ×${groupIndex + 1}`,
                  tone: group.tone,
                });
              });

              const previousLevel = engine.level;
              engine.level = marbleLevelForScore(engine.score);
              engine.tones = replenishMarbleChain(
                engine.tones,
                marbleColorCount(engine.level),
                marbleChainTarget(engine.level),
              );
              if (engine.level !== previousLevel) {
                engine.retreatRemaining = Math.max(0, engine.retreatRemaining - 8);
                engine.pulse = 1;
              }
            } else {
              engine.combo = 0;
            }

            if (engine.score > engine.best) {
              engine.best = engine.score;
              window.localStorage.setItem(MARBLE_BEST_KEY, String(engine.best));
            }
            syncMarbleView();
          } else if (
            engine.shot.x < -40 ||
            engine.shot.x > width + 40 ||
            engine.shot.y < -40 ||
            engine.shot.y > height + 40
          ) {
            engine.shot = null;
          }
        }

        engine.particles = engine.particles
          .map((particle) => ({
            ...particle,
            ...(particle.delay > 0
              ? { delay: particle.delay - elapsed }
              : {
                  x: particle.x + particle.vx * elapsed,
                  y: particle.y + particle.vy * elapsed,
                  vx: particle.vx * 0.955,
                  vy: particle.vy * 0.955 + 38 * elapsed,
                  life: particle.life - elapsed,
                }),
          }))
          .filter((particle) => particle.life > 0);
        engine.bursts = engine.bursts
          .map((burst) => ({ ...burst, age: burst.age + elapsed }))
          .filter((burst) => burst.age < burst.delay + burst.duration);
        engine.labels = engine.labels
          .map((label) => ({ ...label, life: label.life - elapsed }))
          .filter((label) => label.life > 0);
      }

      context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
      context.clearRect(0, 0, width, height);

      const background = context.createRadialGradient(
        width * 0.5,
        height * 0.5,
        10,
        width * 0.5,
        height * 0.5,
        width * 0.62,
      );
      background.addColorStop(0, "rgba(31, 48, 75, 0.16)");
      background.addColorStop(1, "rgba(3, 9, 20, 0.08)");
      context.fillStyle = background;
      context.fillRect(0, 0, width, height);

      context.save();
      context.beginPath();
      path.forEach((point, index) => {
        if (index === 0) context.moveTo(point.x, point.y);
        else context.lineTo(point.x, point.y);
      });
      context.lineCap = "round";
      context.lineJoin = "round";
      context.shadowColor = "rgba(70, 225, 201, 0.38)";
      context.shadowBlur = 22 + engine.pulse * 26;
      context.strokeStyle = "rgba(4, 12, 24, 0.94)";
      context.lineWidth = ballRadius * 2.48;
      context.stroke();
      context.shadowBlur = 0;
      context.strokeStyle = "rgba(124, 173, 198, 0.2)";
      context.lineWidth = ballRadius * 2.08;
      context.stroke();
      context.setLineDash([2, 8]);
      context.strokeStyle = "rgba(180, 243, 230, 0.28)";
      context.lineWidth = 1.4;
      context.stroke();
      context.restore();

      const goal = path[path.length - 1];
      const goalPulse = 1 + Math.sin(time / 320) * 0.08;
      const goalGradient = context.createRadialGradient(
        goal.x,
        goal.y,
        2,
        goal.x,
        goal.y,
        ballRadius * 2.15,
      );
      goalGradient.addColorStop(0, "rgba(255, 207, 100, 0.98)");
      goalGradient.addColorStop(0.25, "rgba(151, 104, 255, 0.72)");
      goalGradient.addColorStop(1, "rgba(7, 14, 27, 0)");
      context.beginPath();
      context.arc(goal.x, goal.y, ballRadius * 2.15 * goalPulse, 0, Math.PI * 2);
      context.fillStyle = goalGradient;
      context.fill();

      for (let index = engine.tones.length - 1; index >= 0; index -= 1) {
        const marbleDistance = engine.leadDistance - index * spacing;
        if (marbleDistance < 0 || marbleDistance > pathLength) continue;
        const point = pointOnMarblePath(path, marbleDistance);
        drawMarbleBall(context, point.x, point.y, ballRadius, engine.tones[index]);
      }

      engine.bursts.forEach((burst) => {
        if (burst.age < burst.delay) return;
        const progress = Math.min(1, (burst.age - burst.delay) / burst.duration);
        const scale = progress < 0.22
          ? 1 + (progress / 0.22) * 0.42
          : 1.42 * Math.max(0.04, 1 - (progress - 0.22) / 0.78);
        const alpha = Math.max(0, 1 - progress);
        const ringRadius = ballRadius * (1.15 + progress * 2.15);

        drawMarbleBall(
          context,
          burst.x,
          burst.y,
          ballRadius * scale,
          burst.tone,
          alpha,
        );

        context.save();
        context.globalAlpha = alpha * 0.82;
        context.strokeStyle = progress < 0.28 ? "#ffffff" : MARBLE_PALETTE[burst.tone];
        context.shadowColor = MARBLE_PALETTE[burst.tone];
        context.shadowBlur = 14 + progress * 16;
        context.lineWidth = Math.max(1, 2.2 * (1 - progress));
        context.beginPath();
        context.arc(burst.x, burst.y, ringRadius, 0, Math.PI * 2);
        context.stroke();
        context.restore();
      });

      const centerX = width * 0.5;
      const centerY = height * 0.52;
      context.save();
      context.translate(centerX, centerY);
      context.rotate(engine.aimAngle);
      context.shadowColor = "rgba(88, 231, 201, 0.54)";
      context.shadowBlur = 18;
      const barrel = context.createLinearGradient(6, 0, 38, 0);
      barrel.addColorStop(0, "#2b3b56");
      barrel.addColorStop(0.55, "#d9c386");
      barrel.addColorStop(1, "#87f0d1");
      context.fillStyle = barrel;
      context.beginPath();
      context.roundRect(5, -6, 35, 12, 6);
      context.fill();
      context.restore();

      context.save();
      context.shadowColor = "rgba(109, 234, 205, 0.5)";
      context.shadowBlur = 22;
      context.beginPath();
      context.arc(centerX, centerY, ballRadius * 1.72, 0, Math.PI * 2);
      context.fillStyle = "rgba(7, 16, 31, 0.96)";
      context.fill();
      context.lineWidth = 2;
      context.strokeStyle = "rgba(210, 194, 133, 0.8)";
      context.stroke();
      context.restore();
      drawMarbleBall(context, centerX, centerY, ballRadius * 0.88, engine.nextTone);

      if (engine.shot) {
        drawMarbleBall(context, engine.shot.x, engine.shot.y, ballRadius * 0.88, engine.shot.tone);
      }

      engine.particles.forEach((particle) => {
        if (particle.delay > 0) return;
        context.save();
        const particleProgress = particle.life / particle.maxLife;
        context.globalAlpha = Math.min(1, particleProgress * 1.4);
        context.fillStyle = MARBLE_PALETTE[particle.tone];
        context.shadowColor = MARBLE_PALETTE[particle.tone];
        context.shadowBlur = 10;
        context.beginPath();
        context.arc(
          particle.x,
          particle.y,
          1.5 + particleProgress * 2.6,
          0,
          Math.PI * 2,
        );
        context.fill();
        context.restore();
      });

      engine.labels.forEach((label) => {
        const progress = 1 - label.life / label.maxLife;
        const y = label.y - progress * 42;
        context.save();
        context.globalAlpha = Math.min(1, label.life * 2.4);
        context.translate(label.x, y);
        context.scale(1 + Math.sin(Math.min(1, progress * 2.2) * Math.PI) * 0.16, 1);
        context.font = "900 13px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
        context.textAlign = "center";
        context.textBaseline = "middle";
        context.lineWidth = 4;
        context.strokeStyle = "rgba(3, 10, 21, 0.88)";
        context.strokeText(label.text, 0, 0);
        context.fillStyle = MARBLE_PALETTE[label.tone];
        context.shadowColor = MARBLE_PALETTE[label.tone];
        context.shadowBlur = 12;
        context.fillText(label.text, 0, 0);
        context.restore();
      });

      if (engine.pulse > 0) {
        const pulseAnchor = engine.bursts.find((burst) => burst.age >= burst.delay) ?? engine.labels[0];
        const pulseX = pulseAnchor?.x ?? width * 0.5;
        const pulseY = pulseAnchor?.y ?? height * 0.5;
        context.save();
        const flash = context.createRadialGradient(
          pulseX,
          pulseY,
          0,
          pulseX,
          pulseY,
          width * 0.52,
        );
        flash.addColorStop(0, `rgba(115, 244, 211, ${engine.pulse * 0.12})`);
        flash.addColorStop(1, "rgba(115, 244, 211, 0)");
        context.fillStyle = flash;
        context.fillRect(0, 0, width, height);
        context.restore();
      }

      frame = window.requestAnimationFrame(render);
    }

    frame = window.requestAnimationFrame(render);
    return () => window.cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    function handleMarbleKeys(event: KeyboardEvent) {
      const engine = engineRef.current;
      if (view.status === "ready" || view.status === "over") {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          startMarbles();
        }
        return;
      }
      if (event.key === "ArrowLeft") {
        event.preventDefault();
        engine.aimAngle -= 0.12;
      } else if (event.key === "ArrowRight") {
        event.preventDefault();
        engine.aimAngle += 0.12;
      } else if (event.key === " ") {
        event.preventDefault();
        fireMarble();
      }
    }

    window.addEventListener("keydown", handleMarbleKeys);
    return () => window.removeEventListener("keydown", handleMarbleKeys);
  }, [view.status]);

  return (
    <div className="taya-marbles-shell">
      <div className="taya-marbles-hud">
        <ArcadeLevelBadge score={view.score} level2At={260} level3At={680} label={copy.level} />
        <span>{copy.score}<strong>{view.score}</strong></span>
        <span>{copy.best}<strong>{view.best}</strong></span>
        <span className={view.combo > 1 ? "is-hot" : ""}>{copy.combo}<strong>×{Math.max(1, view.combo)}</strong></span>
      </div>
      <div className="taya-marbles-stage">
        <canvas
          ref={canvasRef}
          className="taya-marbles-canvas"
          tabIndex={0}
          aria-label={copy.aim}
          onPointerMove={(event) => aimMarbleAt(event.clientX, event.clientY)}
          onPointerDown={(event) => {
            aimMarbleAt(event.clientX, event.clientY);
            if (engineRef.current.status === "running") fireMarble();
          }}
        />
        <div className="taya-marbles-next" aria-label={copy.next}>
          <small>{copy.next}</small>
          <span style={{ background: MARBLE_PALETTE[view.nextTone] }} />
        </div>
        {view.status !== "running" && (
          <div className="taya-marbles-overlay">
            <span className="taya-marbles-orbit" aria-hidden="true"><i /><i /><i /></span>
            <small>TAYA ARCADE</small>
            <strong>{view.status === "over" ? copy.gameOver : "TAYA MARBLES"}</strong>
            {view.status === "over" && <em>{copy.score}: {view.score}</em>}
            <button type="button" onClick={startMarbles}>
              {view.status === "over" ? copy.restart : copy.start}
            </button>
          </div>
        )}
      </div>
      <p className="taya-marbles-tip">{copy.aim}</p>
    </div>
  );
}

const breakGameCopy = {
  en: {
    open: "Take a tiny break",
    another: "Another game",
    random: "Random pause",
    done: "Nice. Take one breath, then return whenever you’re ready.",
    again: "Again",
    close: "Close game",
    bubble: "Pop bubble",
    odd: "Choose the different tile",
    number: "Choose number",
    card: "Turn over card",
    start: "Tap or press Space to start",
    jump: "Tap · Space · ↑ to jump",
    startButton: "START",
    jumpButton: "JUMP",
    gameOver: "Run complete",
    time: "Time",
    best: "Best",
    restart: "Tap to run again",
    snakeGameOver: "Snake stopped",
    snakeRestart: "Play again",
    score: "Score",
    up: "Move up",
    down: "Move down",
    left: "Move left",
    right: "Move right",
    quizTitle: "Quick check",
    quizHelp: "Solve one small question to unlock your break.",
    quizAnswer: "Your answer",
    quizContinue: "Unlock game",
    quizWrong: "Not quite — try again.",
    flapButton: "FLAP",
    level: "LEVEL",
    combo: "Combo",
    next: "Next",
    marbleAim: "Endless chain · Match 3+ to push it back · Levels get faster",
    games: {
      bubbles: { title: "Bubble pause", help: "Pop the bubbles at your own pace.", progress: "bubbles popped" },
      odd: { title: "Soft focus", help: "Find the tile that is just a little different.", progress: "rounds found" },
      numbers: { title: "Number flow", help: "Tap the numbers from 1 to 9.", progress: "numbers cleared" },
      memory: { title: "Memory clouds", help: "Turn over the cards and find three pairs.", progress: "pairs found" },
      runner: { title: "Taya Runner", help: "Jump over obstacles. The longer you run, the faster it gets.", progress: "running time" },
      snake: { title: "Taya Snake", help: "Collect the fruit without hitting the wall or yourself.", progress: "score" },
      flappy: { title: "Taya Flappy", help: "Flap through the gaps. Each pipe makes the next one faster.", progress: "score" },
      marbles: { title: "Taya Marbles", help: "An endless jewel chain keeps arriving. Match 3+ to push it back; higher levels move faster and add more colours.", progress: "score" },
    },
  },
  ja: {
    open: "ひと休みする",
    another: "別のゲーム",
    random: "ランダム休憩",
    done: "おつかれさまです。ひと呼吸したら、いつでも戻れます。",
    again: "もう一度",
    close: "ゲームを閉じる",
    bubble: "泡をポップ",
    odd: "違うタイルを選ぶ",
    number: "数字を選ぶ",
    card: "カードをめくる",
    start: "タップまたはSpaceでスタート",
    jump: "タップ・Space・↑でジャンプ",
    startButton: "START",
    jumpButton: "JUMP",
    gameOver: "ラン終了",
    time: "タイム",
    best: "ベスト",
    restart: "タップでもう一度",
    snakeGameOver: "ゲーム終了",
    snakeRestart: "もう一度",
    score: "スコア",
    up: "上へ移動",
    down: "下へ移動",
    left: "左へ移動",
    right: "右へ移動",
    quizTitle: "クイッククイズ",
    quizHelp: "簡単な問題に答えるとゲームが開きます。",
    quizAnswer: "答え",
    quizContinue: "ゲームを開く",
    quizWrong: "もう一度お試しください。",
    flapButton: "FLAP",
    level: "LEVEL",
    combo: "コンボ",
    next: "次",
    marbleAim: "無限チェーン · 3個以上消すと後退 · レベルごとに高速化",
    games: {
      bubbles: { title: "バブル休憩", help: "気の向くままに、泡をタップしてください。", progress: "個の泡をポップ" },
      odd: { title: "やさしい集中", help: "少しだけ色の違うタイルを見つけてください。", progress: "ラウンド完了" },
      numbers: { title: "ナンバーフロー", help: "1から9まで順番にタップしてください。", progress: "個の数字をクリア" },
      memory: { title: "雲の記憶", help: "カードをめくって3組のペアを見つけてください。", progress: "組を発見" },
      runner: { title: "Taya Runner", help: "障害物をジャンプ。走り続けるほどスピードが上がります。", progress: "走行タイム" },
      snake: { title: "Taya Snake", help: "壁や自分にぶつからないようにフルーツを集めます。", progress: "スコア" },
      flappy: { title: "Taya Flappy", help: "タップして隙間を通過。進むほど速くなります。", progress: "スコア" },
      marbles: { title: "Taya Marbles", help: "ジュエルは無限に補充されます。3個以上消すと列が後退し、レベルが上がるほど速度と色数が増えます。", progress: "スコア" },
    },
  },
  zh_cn: {
    open: "休息一下",
    another: "换一个游戏",
    random: "随机小休息",
    done: "很好。深呼吸一下，准备好再继续。",
    again: "再来一次",
    close: "关闭小游戏",
    bubble: "戳破泡泡",
    odd: "选择不同的方块",
    number: "选择数字",
    card: "翻开卡片",
    start: "点击或按空格开始",
    jump: "点击 · 空格 · ↑ 跳跃",
    startButton: "开始",
    jumpButton: "跳跃",
    gameOver: "跑酷结束",
    time: "本次",
    best: "最佳",
    restart: "点击再跑一次",
    snakeGameOver: "游戏结束",
    snakeRestart: "再玩一次",
    score: "分数",
    up: "向上移动",
    down: "向下移动",
    left: "向左移动",
    right: "向右移动",
    quizTitle: "快速小测验",
    quizHelp: "答对一道简单题即可进入游戏。",
    quizAnswer: "你的答案",
    quizContinue: "进入游戏",
    quizWrong: "还差一点，请再试一次。",
    flapButton: "拍动",
    level: "等级",
    combo: "连击",
    next: "下一颗",
    marbleAim: "无限球链 · 消除三颗以上即可后退 · 等级越高越快",
    games: {
      bubbles: { title: "泡泡休息", help: "慢慢戳破泡泡，放松一下。", progress: "个泡泡已戳破" },
      odd: { title: "轻松找不同", help: "找出颜色有一点点不同的方块。", progress: "轮已找到" },
      numbers: { title: "数字流", help: "按照1到9的顺序点击数字。", progress: "个数字已完成" },
      memory: { title: "云朵记忆", help: "翻开卡片，找出三组相同图案。", progress: "组已找到" },
      runner: { title: "Taya Runner", help: "跳过障碍物，坚持越久速度越快。", progress: "跑酷时间" },
      snake: { title: "Taya Snake", help: "吃到水果，同时不要撞墙或撞到自己。", progress: "分数" },
      flappy: { title: "Taya Flappy", help: "点击穿过缝隙，每通过一个障碍速度都会加快。", progress: "分数" },
      marbles: { title: "Taya Marbles", help: "宝石球会无限补充。消除三颗以上会把整条球链往回推；等级越高，速度越快、颜色越多。", progress: "分数" },
    },
  },
  zh_tw: {
    open: "休息一下",
    another: "換一個遊戲",
    random: "隨機小休息",
    done: "很好。深呼吸一下，準備好再繼續。",
    again: "再來一次",
    close: "關閉小遊戲",
    bubble: "戳破泡泡",
    odd: "選擇不同的方塊",
    number: "選擇數字",
    card: "翻開卡片",
    start: "點擊或按空格開始",
    jump: "點擊 · 空格 · ↑ 跳躍",
    startButton: "開始",
    jumpButton: "跳躍",
    gameOver: "跑酷結束",
    time: "本次",
    best: "最佳",
    restart: "點擊再跑一次",
    snakeGameOver: "遊戲結束",
    snakeRestart: "再玩一次",
    score: "分數",
    up: "向上移動",
    down: "向下移動",
    left: "向左移動",
    right: "向右移動",
    quizTitle: "快速小測驗",
    quizHelp: "答對一道簡單題即可進入遊戲。",
    quizAnswer: "你的答案",
    quizContinue: "進入遊戲",
    quizWrong: "還差一點，請再試一次。",
    flapButton: "拍動",
    level: "等級",
    combo: "連擊",
    next: "下一顆",
    marbleAim: "無限球鏈 · 消除三顆以上即可後退 · 等級越高越快",
    games: {
      bubbles: { title: "泡泡休息", help: "慢慢戳破泡泡，放鬆一下。", progress: "個泡泡已戳破" },
      odd: { title: "輕鬆找不同", help: "找出顏色有一點點不同的方塊。", progress: "輪已找到" },
      numbers: { title: "數字流", help: "按照1到9的順序點擊數字。", progress: "個數字已完成" },
      memory: { title: "雲朵記憶", help: "翻開卡片，找出三組相同圖案。", progress: "組已找到" },
      runner: { title: "Taya Runner", help: "跳過障礙物，堅持越久速度越快。", progress: "跑酷時間" },
      snake: { title: "Taya Snake", help: "吃到水果，同時不要撞牆或撞到自己。", progress: "分數" },
      flappy: { title: "Taya Flappy", help: "點擊穿過縫隙，每通過一個障礙速度都會加快。", progress: "分數" },
      marbles: { title: "Taya Marbles", help: "寶石球會無限補充。消除三顆以上會把整條球鏈往回推；等級越高，速度越快、顏色越多。", progress: "分數" },
    },
  },
  mn: {
    open: "Take a tiny break",
    another: "Another game",
    random: "Random pause",
    done: "Nice. Take one breath, then return whenever you’re ready.",
    again: "Again",
    close: "Close game",
    bubble: "Pop bubble",
    odd: "Choose the different tile",
    number: "Choose number",
    card: "Turn over card",
    start: "Tap or press Space to start",
    jump: "Tap · Space · ↑ to jump",
    startButton: "START",
    jumpButton: "JUMP",
    gameOver: "Run complete",
    time: "Time",
    best: "Best",
    restart: "Tap to run again",
    snakeGameOver: "Snake stopped",
    snakeRestart: "Play again",
    score: "Score",
    up: "Move up",
    down: "Move down",
    left: "Move left",
    right: "Move right",
    quizTitle: "Quick check",
    quizHelp: "Solve one small question to unlock your break.",
    quizAnswer: "Your answer",
    quizContinue: "Unlock game",
    quizWrong: "Not quite — try again.",
    flapButton: "FLAP",
    level: "LEVEL",
    combo: "Combo",
    next: "Next",
    marbleAim: "Endless chain · Match 3+ to push it back · Levels get faster",
    games: {
      bubbles: { title: "Bubble pause", help: "Pop the bubbles at your own pace.", progress: "bubbles popped" },
      odd: { title: "Soft focus", help: "Find the tile that is just a little different.", progress: "rounds found" },
      numbers: { title: "Number flow", help: "Tap the numbers from 1 to 9.", progress: "numbers cleared" },
      memory: { title: "Memory clouds", help: "Turn over the cards and find three pairs.", progress: "pairs found" },
      runner: { title: "Taya Runner", help: "Jump over obstacles. The longer you run, the faster it gets.", progress: "running time" },
      snake: { title: "Taya Snake", help: "Collect the fruit without hitting the wall or yourself.", progress: "score" },
      flappy: { title: "Taya Flappy", help: "Flap through the gaps. Each pipe makes the next one faster.", progress: "score" },
      marbles: { title: "Taya Marbles", help: "An endless jewel chain keeps arriving. Match 3+ to push it back; higher levels move faster and add more colours.", progress: "score" },
    },
  },
} as const;

const gomokuGameCopy: Record<NaviLanguage, GomokuCopy> = {
  en: {
    choose: "Choose your side",
    host: "Create game",
    hostHelp: "Play Black and create a 6-digit room code.",
    guest: "Join game",
    guestHelp: "Play White by entering the 6-digit room code.",
    sameWifi: "Both devices must use the same Wi-Fi",
    noServer: "No paid server",
    createCode: "Create 6-digit room",
    hostCode: "6-digit room code",
    hostCodeHelp: "Share this 6-digit code with the other player.",
    replyCode: "Guest reply code",
    replyCodeHelp: "Send this reply back to the host.",
    pasteHost: "Enter 6-digit room code",
    makeReply: "Create reply code",
    pasteReply: "Paste the guest reply code",
    connect: "Connect",
    copy: "Copy code",
    copied: "Copied",
    waiting: "Waiting for opponent",
    connecting: "Connecting",
    connected: "Direct connection",
    disconnected: "The connection failed or ended. Please try again.",
    invalidCode: "Room not found. Check the 6-digit code and try again.",
    black: "Black",
    white: "White",
    yourStone: "You are",
    yourTurn: "Your turn",
    theirTurn: "Opponent’s turn",
    blackWins: "Black wins",
    whiteWins: "White wins",
    draw: "Draw",
    newRound: "New round",
    leave: "Leave game",
    back: "Change side",
  },
  ja: {
    choose: "対戦方法を選択",
    host: "対局を作成",
    hostHelp: "黒番として6桁のルームコードを作成します。",
    guest: "対局に参加",
    guestHelp: "6桁のルームコードを入力して白番で参加します。",
    sameWifi: "2台とも同じWi-Fiに接続してください",
    noServer: "追加料金なし",
    createCode: "6桁のルームを作成",
    hostCode: "6桁のルームコード",
    hostCodeHelp: "この6桁のコードを相手に送ってください。",
    replyCode: "参加者の返信コード",
    replyCodeHelp: "この返信コードをホストへ送り返してください。",
    pasteHost: "6桁のルームコード",
    makeReply: "返信コードを作成",
    pasteReply: "参加者の返信コードを貼り付け",
    connect: "接続する",
    copy: "コードをコピー",
    copied: "コピー済み",
    waiting: "相手の参加待ち",
    connecting: "接続中",
    connected: "直接接続",
    disconnected: "接続に失敗したか、接続が終了しました。もう一度お試しください。",
    invalidCode: "ルームが見つかりません。6桁のコードを確認してください。",
    black: "黒",
    white: "白",
    yourStone: "あなた",
    yourTurn: "あなたの番",
    theirTurn: "相手の番",
    blackWins: "黒の勝ち",
    whiteWins: "白の勝ち",
    draw: "引き分け",
    newRound: "新しい対局",
    leave: "退出",
    back: "役割を変更",
  },
  zh_cn: {
    choose: "选择你的身份",
    host: "创建对局",
    hostHelp: "执黑棋，并生成一个6位房间码。",
    guest: "加入对局",
    guestHelp: "输入6位房间码，执白棋加入。",
    sameWifi: "两台设备必须连接同一个 Wi-Fi",
    noServer: "无需付费",
    createCode: "创建6位房间码",
    hostCode: "6位房间码",
    hostCodeHelp: "把这个6位房间码发给另一位玩家。",
    replyCode: "加入方回复码",
    replyCodeHelp: "把这个回复码发回给创建对局的人。",
    pasteHost: "输入6位房间码",
    makeReply: "生成回复码",
    pasteReply: "粘贴对方的回复码",
    connect: "建立连接",
    copy: "复制连接码",
    copied: "已复制",
    waiting: "等待对方加入",
    connecting: "正在连接",
    connected: "设备直连",
    disconnected: "连接失败或已经断开，请重新尝试。",
    invalidCode: "没有找到房间，请检查6位房间码。",
    black: "黑棋",
    white: "白棋",
    yourStone: "你是",
    yourTurn: "轮到你",
    theirTurn: "等待对方",
    blackWins: "黑棋获胜",
    whiteWins: "白棋获胜",
    draw: "平局",
    newRound: "再来一局",
    leave: "退出对局",
    back: "重新选择",
  },
  zh_tw: {
    choose: "選擇你的身分",
    host: "建立對局",
    hostHelp: "執黑棋，並產生一個6位房間碼。",
    guest: "加入對局",
    guestHelp: "輸入6位房間碼，執白棋加入。",
    sameWifi: "兩台裝置必須連接同一個 Wi-Fi",
    noServer: "無需付費",
    createCode: "建立6位房間碼",
    hostCode: "6位房間碼",
    hostCodeHelp: "把這個6位房間碼傳給另一位玩家。",
    replyCode: "加入方回覆碼",
    replyCodeHelp: "把這個回覆碼傳回給建立對局的人。",
    pasteHost: "輸入6位房間碼",
    makeReply: "產生回覆碼",
    pasteReply: "貼上對方的回覆碼",
    connect: "建立連線",
    copy: "複製連線碼",
    copied: "已複製",
    waiting: "等待對方加入",
    connecting: "正在連線",
    connected: "裝置直連",
    disconnected: "連線失敗或已中斷，請重新嘗試。",
    invalidCode: "找不到房間，請檢查6位房間碼。",
    black: "黑棋",
    white: "白棋",
    yourStone: "你是",
    yourTurn: "輪到你",
    theirTurn: "等待對方",
    blackWins: "黑棋獲勝",
    whiteWins: "白棋獲勝",
    draw: "平手",
    newRound: "再來一局",
    leave: "退出對局",
    back: "重新選擇",
  },
  mn: {
    choose: "Choose your side",
    host: "Create game",
    hostHelp: "Play Black and create a 6-digit room code.",
    guest: "Join game",
    guestHelp: "Play White by entering the 6-digit room code.",
    sameWifi: "Both devices must use the same Wi-Fi",
    noServer: "No paid server",
    createCode: "Create 6-digit room",
    hostCode: "6-digit room code",
    hostCodeHelp: "Share this 6-digit code with the other player.",
    replyCode: "Guest reply code",
    replyCodeHelp: "Send this reply back to the host.",
    pasteHost: "Enter 6-digit room code",
    makeReply: "Create reply code",
    pasteReply: "Paste the guest reply code",
    connect: "Connect",
    copy: "Copy code",
    copied: "Copied",
    waiting: "Waiting for opponent",
    connecting: "Connecting",
    connected: "Direct connection",
    disconnected: "The connection failed or ended. Please try again.",
    invalidCode: "Room not found. Check the 6-digit code and try again.",
    black: "Black",
    white: "White",
    yourStone: "You are",
    yourTurn: "Your turn",
    theirTurn: "Opponent’s turn",
    blackWins: "Black wins",
    whiteWins: "White wins",
    draw: "Draw",
    newRound: "New round",
    leave: "Leave game",
    back: "Change side",
  },
};

function BreakGame({ language }: { language: NaviLanguage }) {
  const [revealed, setRevealed] = useState(false);
  const [open, setOpen] = useState(false);
  const [gameKind, setGameKind] = useState<BreakGameKind>("marbles");
  const [quiz, setQuiz] = useState<BreakQuiz>({ prompt: "2 + 3", answer: 5 });
  const [quizAnswer, setQuizAnswer] = useState("");
  const [quizPassed, setQuizPassed] = useState(false);
  const [quizError, setQuizError] = useState(false);
  const [bubbles, setBubbles] = useState<BreakBubble[]>(BREAK_BUBBLES);
  const [oddRound, setOddRound] = useState(0);
  const [oddIndex, setOddIndex] = useState(4);
  const [numberTiles, setNumberTiles] = useState([1, 2, 3, 4, 5, 6, 7, 8, 9]);
  const [nextNumber, setNextNumber] = useState(1);
  const [memoryCards, setMemoryCards] = useState<MemoryCard[]>(
    MEMORY_SYMBOLS.flatMap((symbol, index) => [
      { id: index * 2, symbol },
      { id: index * 2 + 1, symbol },
    ]),
  );
  const [flippedCards, setFlippedCards] = useState<number[]>([]);
  const [matchedSymbols, setMatchedSymbols] = useState<string[]>([]);
  const [memoryLocked, setMemoryLocked] = useState(false);
  const copy = breakGameCopy[language];
  const popped = BREAK_BUBBLES.length - bubbles.length;

  const gameProgress = {
    bubbles: { value: popped, max: BREAK_BUBBLES.length },
    odd: { value: oddRound, max: 5 },
    numbers: { value: Math.min(nextNumber - 1, 9), max: 9 },
    memory: { value: matchedSymbols.length, max: MEMORY_SYMBOLS.length },
    runner: { value: 0, max: 1 },
    snake: { value: 0, max: 1 },
    flappy: { value: 0, max: 1 },
    marbles: { value: 0, max: 1 },
  }[gameKind];
  const isArcadeGame = ["runner", "snake", "flappy", "marbles"].includes(gameKind);
  const isComplete = !isArcadeGame && gameProgress.value >= gameProgress.max;

  useEffect(() => {
    const timer = window.setTimeout(() => setRevealed(true), 9000);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (!open) return;
    function closeOnEscape(event: KeyboardEvent) {
      if (event.key === "Escape") setOpen(false);
    }
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [open]);

  function resetGame(kind = gameKind) {
    setBubbles([...BREAK_BUBBLES]);
    setOddRound(0);
    setOddIndex(randomBreakIndex(9));
    setNumberTiles(shuffled([1, 2, 3, 4, 5, 6, 7, 8, 9]));
    setNextNumber(1);
    setMemoryCards(createMemoryCards());
    setFlippedCards([]);
    setMatchedSymbols([]);
    setMemoryLocked(false);
    setGameKind(kind);
  }

  function openRunner() {
    resetGame("marbles");
    setQuiz(createBreakQuiz());
    setQuizAnswer("");
    setQuizPassed(false);
    setQuizError(false);
    setOpen(true);
  }

  function checkQuizAnswer() {
    if (Number(quizAnswer.trim()) !== quiz.answer) {
      setQuizAnswer("");
      setQuizError(true);
      return;
    }

    setQuizPassed(true);
    setQuizError(false);
    resetGame("marbles");
  }

  function selectOddTile(index: number) {
    if (index !== oddIndex || oddRound >= 5) return;
    const nextRound = oddRound + 1;
    setOddRound(nextRound);
    if (nextRound < 5) setOddIndex(randomBreakIndex(9));
  }

  function selectNumber(value: number) {
    if (value === nextNumber) setNextNumber((current) => current + 1);
  }

  function flipMemoryCard(index: number) {
    const card = memoryCards[index];
    if (
      memoryLocked ||
      flippedCards.includes(index) ||
      matchedSymbols.includes(card.symbol)
    ) return;

    const nextFlipped = [...flippedCards, index];
    setFlippedCards(nextFlipped);
    if (nextFlipped.length !== 2) return;

    setMemoryLocked(true);
    const [firstIndex, secondIndex] = nextFlipped;
    const isMatch = memoryCards[firstIndex].symbol === memoryCards[secondIndex].symbol;
    window.setTimeout(() => {
      if (isMatch) {
        setMatchedSymbols((current) => [...current, memoryCards[firstIndex].symbol]);
      }
      setFlippedCards([]);
      setMemoryLocked(false);
    }, isMatch ? 380 : 700);
  }

  function renderCurrentGame() {
    if (gameKind === "marbles") {
      return (
        <TayaMarbles
          copy={{
            start: copy.startButton,
            restart: copy.snakeRestart,
            gameOver: copy.snakeGameOver,
            score: copy.score,
            best: copy.best,
            level: copy.level,
            combo: copy.combo,
            next: copy.next,
            aim: copy.marbleAim,
          }}
        />
      );
    }

    if (gameKind === "flappy") {
      return (
        <TayaFlappy
          copy={{
            start: copy.start,
            startButton: copy.startButton,
            gameOver: copy.snakeGameOver,
            score: copy.score,
            best: copy.best,
            restart: copy.snakeRestart,
            flap: copy.flapButton,
            level: copy.level,
          }}
        />
      );
    }

    if (gameKind === "snake") {
      return (
        <TayaSnake
          copy={{
            start: copy.startButton,
            gameOver: copy.snakeGameOver,
            score: copy.score,
            best: copy.best,
            restart: copy.snakeRestart,
            up: copy.up,
            down: copy.down,
            left: copy.left,
            right: copy.right,
            level: copy.level,
          }}
        />
      );
    }

    if (gameKind === "runner") {
      return (
        <TayaRunner
          copy={{
            start: copy.start,
            jump: copy.jump,
            startButton: copy.startButton,
            jumpButton: copy.jumpButton,
            gameOver: copy.gameOver,
            time: copy.time,
            best: copy.best,
            restart: copy.restart,
            level: copy.level,
          }}
        />
      );
    }

    if (gameKind === "bubbles") {
      return bubbles.map((bubble, index) => (
        <button
          key={bubble.id}
          className={`break-bubble tone-${bubble.tone}`}
          type="button"
          aria-label={`${copy.bubble} ${index + 1}`}
          style={{
            left: `${bubble.x}%`,
            top: `${bubble.y}%`,
            width: bubble.size,
            height: bubble.size,
            animationDelay: `${bubble.delay}s`,
          }}
          onClick={() => setBubbles((current) => current.filter((item) => item.id !== bubble.id))}
        />
      ));
    }

    if (gameKind === "odd") {
      return (
        <div className={`break-odd-grid palette-${oddRound % 4}`}>
          {Array.from({ length: 9 }, (_, index) => (
            <button
              key={`${oddRound}-${index}`}
              className={index === oddIndex ? "is-odd" : ""}
              type="button"
              aria-label={`${copy.odd} ${index + 1}`}
              onClick={() => selectOddTile(index)}
            />
          ))}
        </div>
      );
    }

    if (gameKind === "numbers") {
      return (
        <div className="break-number-grid">
          {numberTiles.map((number) => (
            <button
              key={number}
              className={number < nextNumber ? "is-cleared" : ""}
              type="button"
              aria-label={`${copy.number} ${number}`}
              onClick={() => selectNumber(number)}
            >
              {number < nextNumber ? "✓" : number}
            </button>
          ))}
        </div>
      );
    }

    return (
      <div className="break-memory-grid">
        {memoryCards.map((card, index) => {
          const isFaceUp = flippedCards.includes(index) || matchedSymbols.includes(card.symbol);
          return (
            <button
              key={card.id}
              className={`${isFaceUp ? "is-face-up" : ""} ${matchedSymbols.includes(card.symbol) ? "is-matched" : ""}`}
              type="button"
              aria-label={`${copy.card} ${index + 1}`}
              aria-pressed={isFaceUp}
              onClick={() => flipMemoryCard(index)}
            >
              <span>{isFaceUp ? card.symbol : "?"}</span>
            </button>
          );
        })}
      </div>
    );
  }

  return (
    <>
      <button
        className={`break-game-trigger ${revealed ? "is-visible" : ""}`}
        type="button"
        aria-label={copy.open}
        title={copy.open}
        onClick={openRunner}
      >
        <span aria-hidden="true">✦</span>
      </button>

      {open && (
        <div className="break-game-backdrop" role="presentation" onMouseDown={() => setOpen(false)}>
          <section
            className={`break-game-card ${quizPassed && isArcadeGame ? "is-runner is-25d" : "is-quiz"}`}
            role="dialog"
            aria-modal="true"
            aria-labelledby="break-game-title"
            onMouseDown={(event) => event.stopPropagation()}
          >
            {!quizPassed ? (
              <div className="break-quiz-view">
                <div className="break-game-heading">
                  <div>
                    <span className="break-game-kicker">TAYA TOOL · QUICK CHECK</span>
                    <h2 id="break-game-title">{copy.quizTitle}</h2>
                    <p>{copy.quizHelp}</p>
                  </div>
                  <div className="break-game-heading-actions">
                    <button className="break-game-close" type="button" aria-label={copy.close} onClick={() => setOpen(false)}>×</button>
                  </div>
                </div>

                <form
                  className="break-quiz-form"
                  onSubmit={(event) => {
                    event.preventDefault();
                    checkQuizAnswer();
                  }}
                >
                  <div className="break-quiz-question" aria-live="polite">
                    <span>{quiz.prompt}</span>
                    <strong>= ?</strong>
                  </div>
                  <label htmlFor="break-quiz-answer">{copy.quizAnswer}</label>
                  <div className="break-quiz-answer-row">
                    <input
                      id="break-quiz-answer"
                      type="text"
                      inputMode="numeric"
                      pattern="-?[0-9]*"
                      autoComplete="off"
                      autoFocus
                      value={quizAnswer}
                      onChange={(event) => {
                        setQuizAnswer(event.target.value);
                        setQuizError(false);
                      }}
                    />
                    <button type="submit" disabled={!quizAnswer.trim()}>{copy.quizContinue}</button>
                  </div>
                  {quizError && <p className="break-quiz-error" role="alert">{copy.quizWrong}</p>}
                </form>
              </div>
            ) : (
              <>
            <div className="break-game-heading">
              <div>
                <span className="break-game-kicker">TAYA TOOL · 2.5D ARCADE</span>
                <h2 id="break-game-title">{copy.games[gameKind].title}</h2>
                <p>{copy.games[gameKind].help}</p>
              </div>
              <div className="break-game-heading-actions">
                <button className="break-game-close" type="button" aria-label={copy.close} onClick={() => setOpen(false)}>×</button>
              </div>
            </div>

            <div className="break-game-tabs" role="tablist" aria-label="Choose game">
              <button
                className={gameKind === "marbles" ? "is-active" : ""}
                type="button"
                role="tab"
                aria-selected={gameKind === "marbles"}
                onClick={() => resetGame("marbles")}
              >
                Marbles
              </button>
              <button
                className={gameKind === "runner" ? "is-active" : ""}
                type="button"
                role="tab"
                aria-selected={gameKind === "runner"}
                onClick={() => resetGame("runner")}
              >
                Runner
              </button>
              <button
                className={gameKind === "snake" ? "is-active" : ""}
                type="button"
                role="tab"
                aria-selected={gameKind === "snake"}
                onClick={() => resetGame("snake")}
              >
                Snake
              </button>
              <button
                className={gameKind === "flappy" ? "is-active" : ""}
                type="button"
                role="tab"
                aria-selected={gameKind === "flappy"}
                onClick={() => resetGame("flappy")}
              >
                Flappy
              </button>
            </div>

            {!isArcadeGame && (
              <div className="break-game-progress" aria-live="polite">
                <span style={{ width: `${(gameProgress.value / gameProgress.max) * 100}%` }} />
                <small>{gameProgress.value} / {gameProgress.max} {copy.games[gameKind].progress}</small>
              </div>
            )}

            <div className={`break-game-board game-${gameKind} ${isComplete ? "is-complete" : ""}`}>
              {!isComplete && renderCurrentGame()}
              {isComplete && (
                <div className="break-game-done">
                  <span aria-hidden="true">☁</span>
                  <p>{copy.done}</p>
                  <div className="break-game-done-actions">
                    <button type="button" onClick={() => resetGame()}>{copy.again}</button>
                  </div>
                </div>
              )}
            </div>
              </>
            )}
          </section>
        </div>
      )}
    </>
  );
}

function SlackFormatterPanel({
  theme,
  language,
  onToggleTheme,
  onLanguageChange,
  onSelectTool,
}: {
  theme: "light" | "dark";
  language: NaviLanguage;
  onToggleTheme: () => void;
  onLanguageChange: (language: NaviLanguage) => void;
  onSelectTool: (tool: ToolView) => void;
}) {
  const uiLanguage: Language =
    language === "ja"
      ? "ja"
      : language === "zh_cn" || language === "zh_tw"
        ? "zh"
        : "en";
  const t = slackTranslations[uiLanguage];
  const [rawProfiles, setRawProfiles] = useState("");
  const [experts, setExperts] = useState<SlackExpertRecord[]>([]);
  const [notice, setNotice] = useState("");
  const [noticeType, setNoticeType] = useState<"success" | "error" | "">("");
  const [copiedId, setCopiedId] = useState("");
  const [editingId, setEditingId] = useState("");

  function generatePosts() {
    const parsed = parseSlackExperts(rawProfiles);
    if (!parsed.length) {
      setExperts([]);
      setNotice(t.parseError);
      setNoticeType("error");
      return;
    }
    setExperts(parsed);
    setNotice(`${parsed.length} ${t.found}`);
    setNoticeType("success");
    window.setTimeout(() => {
      document.getElementById("slack-results")?.scrollIntoView({ behavior: "smooth" });
    }, 0);
  }

  function clearPosts() {
    setRawProfiles("");
    setExperts([]);
    setNotice("");
    setNoticeType("");
    setCopiedId("");
    setEditingId("");
  }

  async function copyExpert(expert: SlackExpertRecord) {
    await writeSlackClipboard(
      formatSlackExpert(expert),
      formatSlackExpertHtml(expert),
    );
    setCopiedId(`${expert.id}-slack`);
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copySingleExpertList(expert: SlackExpertRecord) {
    await writeSlackClipboard(
      formatSlackExpertList([expert]),
      formatSlackExpertListHtml([expert]),
    );
    setCopiedId(`${expert.id}-expert-list`);
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copySingleExpertForCanvas(expert: SlackExpertRecord) {
    await writeCanvasClipboard(formatSlackExpertForCanvas(expert));
    setCopiedId(`${expert.id}-canvas`);
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyAllExperts() {
    const combined = experts
      .map((expert) => formatSlackExpertForCombinedCopy(expert))
      .join("\n\n\n");
    const combinedHtml = experts
      .map((expert) => formatSlackExpertHtmlForCombinedCopy(expert))
      .join("<br>");
    await writeSlackClipboard(combined, `<div>${combinedHtml}</div>`);
    setCopiedId("all");
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyExpertList() {
    await writeSlackClipboard(
      formatSlackExpertList(experts),
      formatSlackExpertListHtml(experts),
    );
    setCopiedId("expert-list");
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyForCanvas() {
    await writeCanvasClipboard(formatSlackCanvas(experts));
    setCopiedId("canvas");
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyAvailability(
    expert: SlackExpertRecord,
    includeIntroduction = false,
  ) {
    const plainText = formatSlackAvailabilityCopy(expert, includeIntroduction);
    if (!plainText) {
      setNotice(t.noAvailabilityToCopy);
      setNoticeType("error");
      return;
    }
    await writeSlackClipboard(
      plainText,
      formatSlackAvailabilityCopyHtml(expert, includeIntroduction),
    );
    setCopiedId(
      `${expert.id}-${includeIntroduction ? "availability-introduction" : "availability"}`,
    );
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyAllAvailability(includeIntroduction = false) {
    const formatted = formatAllSlackAvailabilityCopies(
      experts,
      includeIntroduction,
    );
    if (!formatted.plainText) {
      setNotice(t.noAvailabilityToCopy);
      setNoticeType("error");
      return;
    }
    await writeSlackClipboard(formatted.plainText, formatted.html);
    setCopiedId(
      includeIntroduction
        ? "all-availability-introduction"
        : "all-availability",
    );
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  function updateExpert(
    expertId: string,
    field: keyof Omit<SlackExpertRecord, "warnings">,
    value: string,
  ) {
    setExperts((current) =>
      current.map((expert) =>
        expert.id === expertId ? { ...expert, [field]: value } : expert,
      ),
    );
  }

  return (
    <main className="app-shell slack-shell">
      <div className="container">
        <header className="topbar">
          <div>
            <div className="eyebrow">TAYA TOOL</div>
            <h1>
              {t.title} <span>{t.version}</span>
            </h1>
            <p className="subtitle">{t.subtitle}</p>
          </div>
          <div className="controls">
            <label className="sr-only" htmlFor="slack-language">
              Language
            </label>
            <select
              id="slack-language"
              value={language}
              onChange={(event) =>
                onLanguageChange(event.target.value as NaviLanguage)
              }
            >
              <option value="en">English</option>
              <option value="ja">日本語</option>
              <option value="zh_cn">中文（简体）</option>
              <option value="zh_tw">中文（繁體）</option>
              <option value="mn">Монгол</option>
            </select>
            <button
              className="theme-toggle"
              type="button"
              onClick={onToggleTheme}
              aria-label="Toggle theme"
            >
              {theme === "light" ? "🌙" : "☀️"}
            </button>
          </div>
        </header>

        <ToolSwitcher active="slack" onSelect={onSelectTool} />

        <div className="privacy-note">
          <span aria-hidden="true">🔒</span>
          {t.privacy}
        </div>

        <section className="card">
          <div className="section-heading">
            <div>
              <h2>{t.inputTitle}</h2>
              <p>{t.inputHelp}</p>
            </div>
          </div>
          <label className="field-label" htmlFor="slack-raw-experts">
            {t.label}
          </label>
          <textarea
            id="slack-raw-experts"
            className="raw-input slack-raw-input"
            value={rawProfiles}
            onChange={(event) => setRawProfiles(event.target.value)}
            placeholder={t.placeholder}
            spellCheck={false}
          />
          <div className="button-row">
            <button className="button button-primary" type="button" onClick={generatePosts}>
              {t.generate}
            </button>
            <button className="button button-danger" type="button" onClick={clearPosts}>
              {t.clear}
            </button>
          </div>
          {notice && (
            <div className={`message ${noticeType}`} role="status">
              {notice}
            </div>
          )}
        </section>

        <section className="card slack-results" id="slack-results">
          <div className="section-heading">
            <div>
              <h2>{t.results}</h2>
              <p>{t.resultsHelp}</p>
            </div>
            {experts.length > 0 && (
              <div className="slack-results-actions">
                <button
                  className="button button-primary slack-canvas-button"
                  type="button"
                  onClick={copyForCanvas}
                >
                  {copiedId === "canvas" ? t.copiedCanvas : t.copyAllCanvas}
                </button>
                <button
                  className="button button-muted"
                  type="button"
                  onClick={copyExpertList}
                >
                  {copiedId === "expert-list"
                    ? t.copiedExpertList
                    : t.copyAllExpertList}
                </button>
                <button
                  className="button button-secondary"
                  type="button"
                  onClick={copyAllExperts}
                >
                  {copiedId === "all" ? t.copiedAll : t.copyAll}
                </button>
                <div className="slack-availability-actions">
                  <button
                    className="button button-muted"
                    type="button"
                    onClick={() => copyAllAvailability(false)}
                  >
                    {copiedId === "all-availability"
                      ? t.copiedAllAvailability
                      : t.copyAllAvailability}
                  </button>
                  <button
                    className="button button-muted"
                    type="button"
                    onClick={() => copyAllAvailability(true)}
                  >
                    {copiedId === "all-availability-introduction"
                      ? t.copiedAllAvailabilityWithIntroduction
                      : t.copyAllAvailabilityWithIntroduction}
                  </button>
                </div>
              </div>
            )}
          </div>

          {!experts.length ? (
            <div className="empty-state">{t.empty}</div>
          ) : (
            <div className="slack-expert-list">
              {experts.map((expert) => {
                const screening = cleanText(expert.screeningText);
                const history = slackHistoryItems(expert.employmentHistory);
                const availability = slackAvailability(expert);
                const availabilityRows = slackAvailabilityRows(expert.availability);
                const isEditing = editingId === expert.id;
                return (
                  <article className="slack-expert-card" key={expert.id}>
                    <div className="slack-expert-toolbar">
                      <div>
                        <strong>{expert.number} · {expert.name}</strong>
                        <small>{expert.company}</small>
                      </div>
                      <div className="slack-toolbar-actions">
                        <button
                          className="button button-muted"
                          type="button"
                          onClick={() => setEditingId(isEditing ? "" : expert.id)}
                        >
                          {isEditing ? t.doneEditing : t.edit}
                        </button>
                        <button
                          className="button button-muted slack-copy-button"
                          type="button"
                          onClick={() => copySingleExpertForCanvas(expert)}
                        >
                          {copiedId === `${expert.id}-canvas`
                            ? t.copiedCanvas
                            : t.copyCanvas}
                        </button>
                        <button
                          className="button button-muted slack-copy-button"
                          type="button"
                          onClick={() => copySingleExpertList(expert)}
                        >
                          {copiedId === `${expert.id}-expert-list`
                            ? t.copiedExpertList
                            : t.copyExpertList}
                        </button>
                        <button
                          className="button button-primary slack-copy-button"
                          type="button"
                          onClick={() => copyExpert(expert)}
                        >
                          {copiedId === `${expert.id}-slack` ? t.copied : t.copy}
                        </button>
                      </div>
                    </div>
                    <div className="slack-availability-copy-row">
                      <span>{availability.heading}</span>
                      <div>
                        <button
                          className="button button-muted"
                          type="button"
                          disabled={!availability.slots.length}
                          title={
                            availability.slots.length ? undefined : t.noAvailability
                          }
                          onClick={() => copyAvailability(expert, false)}
                        >
                          {copiedId === `${expert.id}-availability`
                            ? t.copiedAvailability
                            : t.copyAvailability}
                        </button>
                        <button
                          className="button button-muted"
                          type="button"
                          disabled={!availability.slots.length}
                          title={
                            availability.slots.length ? undefined : t.noAvailability
                          }
                          onClick={() => copyAvailability(expert, true)}
                        >
                          {copiedId === `${expert.id}-availability-introduction`
                            ? t.copiedAvailabilityWithIntroduction
                            : t.copyAvailabilityWithIntroduction}
                        </button>
                      </div>
                    </div>
                    {isEditing && (
                      <div className="slack-editor slack-screening-editor">
                        <p className="slack-editor-help">{t.editHelp}</p>
                        <details className="slack-edit-section" open>
                          <summary>{t.screeningEditorLabel}</summary>
                          <div className="slack-edit-section-body">
                            <label>
                              <span>{t.screeningLabel}</span>
                              <input
                                value={expert.screeningLabel}
                                onChange={(event) =>
                                  updateExpert(expert.id, "screeningLabel", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.screeningEditorLabel}</span>
                              <textarea
                                value={expert.screeningText}
                                onChange={(event) =>
                                  updateExpert(expert.id, "screeningText", event.target.value)
                                }
                                spellCheck={false}
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.basicFieldsGroup}</summary>
                          <div className="slack-edit-section-body slack-edit-grid">
                            <label>
                              <span>{t.number}</span>
                              <input
                                value={expert.number}
                                onChange={(event) =>
                                  updateExpert(expert.id, "number", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.name}</span>
                              <input
                                value={expert.name}
                                onChange={(event) =>
                                  updateExpert(expert.id, "name", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.company}</span>
                              <input
                                value={expert.company}
                                onChange={(event) =>
                                  updateExpert(expert.id, "company", event.target.value)
                                }
                              />
                            </label>
                            <label className="slack-edit-wide">
                              <span>{t.titleField}</span>
                              <input
                                value={expert.title}
                                onChange={(event) =>
                                  updateExpert(expert.id, "title", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.introductionGroup}</summary>
                          <div className="slack-edit-section-body">
                            <label>
                              <span>{t.introduction}</span>
                              <textarea
                                value={expert.introduction}
                                onChange={(event) =>
                                  updateExpert(expert.id, "introduction", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.historyGroup}</summary>
                          <div className="slack-edit-section-body slack-edit-grid">
                            <label className="slack-edit-wide">
                              <span>{t.history}</span>
                              <textarea
                                value={expert.employmentHistory}
                                onChange={(event) =>
                                  updateExpert(expert.id, "employmentHistory", event.target.value)
                                }
                              />
                            </label>
                            <label className="slack-edit-wide">
                              <span>{t.availability}</span>
                              <textarea
                                value={expert.availability}
                                onChange={(event) =>
                                  updateExpert(expert.id, "availability", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.location}</span>
                              <input
                                value={expert.location}
                                onChange={(event) =>
                                  updateExpert(expert.id, "location", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.fee}</span>
                              <input
                                value={expert.fee}
                                onChange={(event) =>
                                  updateExpert(expert.id, "fee", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>
                      </div>
                    )}
                    <div className="slack-preview">
                      <p className="slack-headline">
                        <strong>{expert.number} - {expert.name} - {slackAvailabilityTitle(expert)}</strong>
                      </p>
                      {expert.introduction && <p>{expert.introduction}</p>}
                      {screening && (
                        <pre className="slack-code-block">{expert.screeningLabel}{"\n\n"}{screening}</pre>
                      )}
                      {history.length > 0 && (
                        <div className="slack-history">
                          <strong>{t.employment}</strong>
                          <div className="slack-history-grid">
                            {history.map(({ date, detail }, index) => (
                              <div className="slack-history-box" key={`${expert.id}-history-${index}`}>
                                {date && <span className="slack-history-date">{date}</span>}
                                {detail && <span className="slack-history-detail">{detail}</span>}
                              </div>
                            ))}
                          </div>
                        </div>
                      )}
                      {availabilityRows.length > 0 && (
                        <div className="slack-availability">
                          <ul>
                            {availabilityRows.map(({ date, time }, index) => (
                              <li key={`${expert.id}-slot-${index}`}>
                                <div className="slack-availability-date-row">
                                  <span>{date && <code>{date}</code>}{" "}</span><code className="slack-availability-time">{time}</code>
                                </div>
                              </li>
                            ))}
                          </ul>
                        </div>
                      )}
                      {expert.location && <p>This specialist is based in {expert.location}.</p>}
                      {expert.fee && <p className="slack-fee"><strong>{expert.fee}</strong></p>}
                    </div>
                  </article>
                );
              })}
            </div>
          )}
        </section>

        <footer>Taya Tool · Slack Formatter</footer>
      </div>
    </main>
  );
}

function TeamsFormatterPanel({
  theme,
  language,
  onToggleTheme,
  onLanguageChange,
  onSelectTool,
}: {
  theme: "light" | "dark";
  language: NaviLanguage;
  onToggleTheme: () => void;
  onLanguageChange: (language: NaviLanguage) => void;
  onSelectTool: (tool: ToolView) => void;
}) {
  const uiLanguage: Language =
    language === "ja"
      ? "ja"
      : language === "zh_cn" || language === "zh_tw"
        ? "zh"
        : "en";
  const t = teamsTranslations[uiLanguage];
  const [rawProfiles, setRawProfiles] = useState("");
  const [experts, setExperts] = useState<SlackExpertRecord[]>([]);
  const [notice, setNotice] = useState("");
  const [noticeType, setNoticeType] = useState<"success" | "error" | "">("");
  const [copiedId, setCopiedId] = useState("");
  const [editingId, setEditingId] = useState("");
  const copyParts = useMemo(() => splitTeamsCopies(experts), [experts]);

  function generatePosts() {
    const parsed = parseSlackExperts(rawProfiles, false);
    if (!parsed.length) {
      setExperts([]);
      setNotice(t.parseError);
      setNoticeType("error");
      return;
    }
    setExperts(parsed);
    setNotice(`${parsed.length} ${t.found}`);
    setNoticeType("success");
    window.setTimeout(() => {
      document.getElementById("teams-results")?.scrollIntoView({ behavior: "smooth" });
    }, 0);
  }

  function clearPosts() {
    setRawProfiles("");
    setExperts([]);
    setNotice("");
    setNoticeType("");
    setCopiedId("");
    setEditingId("");
  }

  async function copyExpert(expert: SlackExpertRecord) {
    await writeSlackClipboard(
      formatTeamsExpert(expert),
      formatTeamsExpertHtml(expert),
    );
    setCopiedId(`${expert.id}-teams`);
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyExpertList() {
    await writeSlackClipboard(
      formatTeamsExpertList(experts),
      formatTeamsExpertListHtml(experts),
    );
    setCopiedId("teams-list");
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  async function copyTeamsPart(index: number) {
    const part = copyParts[index];
    if (!part) return;
    await writeSlackClipboard(part.plain, part.html);
    setCopiedId(`teams-part-${index}`);
    window.setTimeout(() => setCopiedId(""), 1800);
  }

  function updateExpert(
    expertId: string,
    field: keyof Omit<SlackExpertRecord, "warnings">,
    value: string,
  ) {
    setExperts((current) =>
      current.map((expert) =>
        expert.id === expertId ? { ...expert, [field]: value } : expert,
      ),
    );
  }

  return (
    <main className="app-shell slack-shell teams-shell">
      <div className="container">
        <header className="topbar">
          <div>
            <div className="eyebrow">TAYA TOOL</div>
            <h1>
              {t.title} <span>{t.version}</span>
            </h1>
            <p className="subtitle">{t.subtitle}</p>
          </div>
          <div className="controls">
            <label className="sr-only" htmlFor="teams-language">
              Language
            </label>
            <select
              id="teams-language"
              value={language}
              onChange={(event) =>
                onLanguageChange(event.target.value as NaviLanguage)
              }
            >
              <option value="en">English</option>
              <option value="ja">日本語</option>
              <option value="zh_cn">中文（简体）</option>
              <option value="zh_tw">中文（繁體）</option>
              <option value="mn">Монгол</option>
            </select>
            <button
              className="theme-toggle"
              type="button"
              onClick={onToggleTheme}
              aria-label="Toggle theme"
            >
              {theme === "light" ? "🌙" : "☀️"}
            </button>
          </div>
        </header>

        <ToolSwitcher active="teams" onSelect={onSelectTool} />

        <div className="privacy-note teams-privacy-note">
          <span aria-hidden="true">🔒</span>
          {t.privacy}
        </div>

        <section className="card">
          <div className="section-heading">
            <div>
              <h2>{t.inputTitle}</h2>
              <p>{t.inputHelp}</p>
            </div>
          </div>
          <label className="field-label" htmlFor="teams-raw-experts">
            {t.label}
          </label>
          <textarea
            id="teams-raw-experts"
            className="raw-input slack-raw-input"
            value={rawProfiles}
            onChange={(event) => setRawProfiles(event.target.value)}
            placeholder={t.placeholder}
            spellCheck={false}
          />
          <div className="button-row">
            <button className="button button-primary" type="button" onClick={generatePosts}>
              {t.generate}
            </button>
            <button className="button button-danger" type="button" onClick={clearPosts}>
              {t.clear}
            </button>
          </div>
          {notice && (
            <div className={`message ${noticeType}`} role="status">
              {notice}
            </div>
          )}
        </section>

        <section className="card slack-results teams-results" id="teams-results">
          <div className="section-heading">
            <div>
              <h2>{t.results}</h2>
              <p>{t.resultsHelp}</p>
            </div>
            {experts.length > 0 && (
              <div className="slack-results-actions teams-results-actions">
                <button
                  className="button button-muted"
                  type="button"
                  onClick={copyExpertList}
                >
                  {copiedId === "teams-list" ? t.copiedList : t.copyList}
                </button>
                {copyParts.map((_, index) => (
                  <button
                    className="button button-primary"
                    type="button"
                    key={`teams-copy-part-${index}`}
                    onClick={() => copyTeamsPart(index)}
                  >
                    {copiedId === `teams-part-${index}`
                      ? t.copiedAll
                      : copyParts.length === 1
                        ? t.copyAll
                        : `${t.copyPart} ${index + 1}/${copyParts.length}`}
                  </button>
                ))}
              </div>
            )}
          </div>

          {!experts.length ? (
            <div className="empty-state">{t.empty}</div>
          ) : (
            <div className="slack-expert-list">
              {experts.map((expert) => {
                const screeningEntries = teamsScreeningEntries(expert);
                const history = slackHistoryItems(expert.employmentHistory);
                const availability = slackAvailability(expert);
                const isEditing = editingId === expert.id;
                return (
                  <article className="slack-expert-card teams-expert-card" key={expert.id}>
                    <div className="slack-expert-toolbar">
                      <div>
                        <strong>{expert.number} · {expert.name}</strong>
                        <small>{expert.company}</small>
                      </div>
                      <div className="slack-toolbar-actions teams-toolbar-actions">
                        <button
                          className="button button-muted"
                          type="button"
                          onClick={() => setEditingId(isEditing ? "" : expert.id)}
                        >
                          {isEditing ? t.doneEditing : t.edit}
                        </button>
                        <button
                          className="button button-primary slack-copy-button"
                          type="button"
                          onClick={() => copyExpert(expert)}
                        >
                          {copiedId === `${expert.id}-teams` ? t.copied : t.copy}
                        </button>
                      </div>
                    </div>

                    {isEditing && (
                      <div className="slack-editor teams-editor">
                        <p className="slack-editor-help">{t.editHelp}</p>
                        <details className="slack-edit-section" open>
                          <summary>{t.screeningEditorLabel}</summary>
                          <div className="slack-edit-section-body">
                            <label>
                              <span>{t.screeningLabel}</span>
                              <input
                                value={expert.screeningLabel}
                                onChange={(event) =>
                                  updateExpert(expert.id, "screeningLabel", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.screeningEditorLabel}</span>
                              <textarea
                                value={expert.screeningText}
                                onChange={(event) =>
                                  updateExpert(expert.id, "screeningText", event.target.value)
                                }
                                spellCheck={false}
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.basicFieldsGroup}</summary>
                          <div className="slack-edit-section-body slack-edit-grid">
                            <label>
                              <span>{t.number}</span>
                              <input
                                value={expert.number}
                                onChange={(event) =>
                                  updateExpert(expert.id, "number", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.name}</span>
                              <input
                                value={expert.name}
                                onChange={(event) =>
                                  updateExpert(expert.id, "name", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.company}</span>
                              <input
                                value={expert.company}
                                onChange={(event) =>
                                  updateExpert(expert.id, "company", event.target.value)
                                }
                              />
                            </label>
                            <label className="slack-edit-wide">
                              <span>{t.titleField}</span>
                              <input
                                value={expert.title}
                                onChange={(event) =>
                                  updateExpert(expert.id, "title", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.introductionGroup}</summary>
                          <div className="slack-edit-section-body">
                            <label>
                              <span>{t.introduction}</span>
                              <textarea
                                value={expert.introduction}
                                onChange={(event) =>
                                  updateExpert(expert.id, "introduction", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>

                        <details className="slack-edit-section">
                          <summary>{t.historyGroup}</summary>
                          <div className="slack-edit-section-body slack-edit-grid">
                            <label className="slack-edit-wide">
                              <span>{t.history}</span>
                              <textarea
                                value={expert.employmentHistory}
                                onChange={(event) =>
                                  updateExpert(expert.id, "employmentHistory", event.target.value)
                                }
                              />
                            </label>
                            <label className="slack-edit-wide">
                              <span>{t.availability}</span>
                              <textarea
                                value={expert.availability}
                                onChange={(event) =>
                                  updateExpert(expert.id, "availability", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.location}</span>
                              <input
                                value={expert.location}
                                onChange={(event) =>
                                  updateExpert(expert.id, "location", event.target.value)
                                }
                              />
                            </label>
                            <label>
                              <span>{t.fee}</span>
                              <input
                                value={expert.fee}
                                onChange={(event) =>
                                  updateExpert(expert.id, "fee", event.target.value)
                                }
                              />
                            </label>
                          </div>
                        </details>
                      </div>
                    )}

                    <div className="slack-preview teams-preview">
                      <p className="teams-headline">
                        <strong>{expert.number} - {expert.name}</strong><br />
                        <strong>✅ {expert.title}</strong>
                      </p>
                      {expert.introduction && <p>{expert.introduction}</p>}
                      {screeningEntries.length > 0 && (
                        <section className="teams-screening-preview">
                          <strong>{expert.screeningLabel || "Screening Questions:"}</strong>
                          {screeningEntries.map((entry, index) => (
                            <div
                              className={`teams-vq-item ${entry.kind}`}
                              key={`${expert.id}-teams-screening-${index}`}
                            >
                              {entry.kind !== "text" && (
                                <b>
                                  {entry.kind === "question" ? "❓" : "✅"} {entry.label}
                                </b>
                              )}
                              <p>{entry.content}</p>
                            </div>
                          ))}
                        </section>
                      )}
                      {history.length > 0 && (
                        <section className="teams-list-section">
                          <strong>EMPLOYMENT HISTORY</strong>
                          <ul>
                            {history.map(({ date, detail }, index) => (
                              <li key={`${expert.id}-teams-history-${index}`}>
                                {[date, detail].filter(Boolean).join(" | ")}
                              </li>
                            ))}
                          </ul>
                        </section>
                      )}
                      {availability.slots.length > 0 && (
                        <section className="teams-list-section teams-availability">
                          <strong>{availability.heading.toUpperCase()}</strong>
                          <ul>
                            {availability.slots.map((slot, index) => (
                              <li key={`${expert.id}-teams-slot-${index}`}>🔴 {slot}</li>
                            ))}
                          </ul>
                        </section>
                      )}
                      {expert.location && <p>This specialist is based in {expert.location}.</p>}
                      {expert.fee && <p><strong>{expert.fee}</strong></p>}
                    </div>
                  </article>
                );
              })}
            </div>
          )}
        </section>

        <footer>Taya Tool · Teams Formatter</footer>
      </div>
    </main>
  );
}

export default function Home() {
  const [activeTool, setActiveTool] = useState<ToolView>("excel-pro");
  const [language, setLanguage] = useState<NaviLanguage>("en");
  const [theme, setTheme] = useState<"light" | "dark">("light");
  const [workflowMode, setWorkflowMode] = useState<WorkflowMode>("create");
  const [raw, setRaw] = useState("");
  const [records, setRecords] = useState<ExpertRecord[]>([]);
  const [existingRecords, setExistingRecords] = useState<ExpertRecord[]>([]);
  const [comparisonItems, setComparisonItems] = useState<ComparisonItem[]>([]);
  const [retainedCount, setRetainedCount] = useState(0);
  const [importedWorkbook, setImportedWorkbook] =
    useState<ImportedWorkbookSummary | null>(null);
  const [readingExcel, setReadingExcel] = useState(false);
  const [fileName, setFileName] = useState("Expert_List_Pro.xlsx");
  const [sheetMode, setSheetMode] = useState<SheetMode>("custom");
  const [singleSheetName, setSingleSheetName] = useState("Expert List");
  const [customSheets, setCustomSheets] = useState(["Expert List"]);
  const [confirmedSheets, setConfirmedSheets] = useState<string[]>([]);
  const [message, setMessage] = useState("");
  const [messageType, setMessageType] = useState<"success" | "error" | "">("");
  const [exporting, setExporting] = useState(false);
  const [includeExpertSummary, setIncludeExpertSummary] = useState(false);
  const [includeUpdateSummary, setIncludeUpdateSummary] = useState(false);
  const [updateSummaryLanguage, setUpdateSummaryLanguage] =
    useState<UpdateSummaryLanguage>("ja");
  const expertLanguage: Language =
    language === "ja"
      ? "ja"
      : language === "zh_cn" || language === "zh_tw"
        ? "zh"
        : "en";
  const t = translations[expertLanguage];

  useEffect(() => {
    const savedLanguage = window.localStorage.getItem(GLOBAL_LANGUAGE_KEY);
    const timer = window.setTimeout(() => {
      if (GLOBAL_LANGUAGES.includes(savedLanguage as NaviLanguage)) {
        setLanguage(savedLanguage as NaviLanguage);
      }
    }, 0);
    return () => window.clearTimeout(timer);
  }, []);

  function changeLanguage(nextLanguage: NaviLanguage) {
    setLanguage(nextLanguage);
    window.localStorage.setItem(GLOBAL_LANGUAGE_KEY, nextLanguage);
  }

  const warningCount = useMemo(
    () => records.reduce((total, record) => total + record.warnings.length, 0),
    [records],
  );

  const comparisonStats = useMemo(
    () =>
      comparisonItems.reduce(
        (stats, item) => ({ ...stats, [item.status]: stats[item.status] + 1 }),
        { new: 0, changed: 0, unchanged: 0 },
      ),
    [comparisonItems],
  );

  const updateSummaryEntries = useMemo(
    () =>
      buildUpdateSummaryEntries(records, existingRecords, comparisonItems),
    [records, existingRecords, comparisonItems],
  );

  const updateSummaryStats = useMemo(
    () =>
      updateSummaryEntries.reduce(
        (stats, entry) => ({
          ...stats,
          [entry.status]: stats[entry.status] + 1,
        }),
        { new: 0, updated: 0, unchanged: 0, retained: 0, removed: 0 },
      ),
    [updateSummaryEntries],
  );

  function changeTheme() {
    const next = theme === "light" ? "dark" : "light";
    setTheme(next);
    document.documentElement.dataset.theme = next;
  }

  function switchWorkflowMode(nextMode: WorkflowMode) {
    setWorkflowMode(nextMode);
    setRaw("");
    setRecords([]);
    setExistingRecords([]);
    setComparisonItems([]);
    setRetainedCount(0);
    setImportedWorkbook(null);
    setSheetMode("custom");
    setSingleSheetName("Expert List");
    setCustomSheets(["Expert List"]);
    setConfirmedSheets([]);
    setIncludeExpertSummary(false);
    setIncludeUpdateSummary(false);
    setUpdateSummaryLanguage("ja");
    setFileName(
      nextMode === "update"
        ? "Expert_List_Pro_updated.xlsx"
        : "Expert_List_Pro.xlsx",
    );
    setMessage("");
    setMessageType("");
  }

  async function loadExistingExcel(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    setReadingExcel(true);
    setMessage("");
    try {
      const { Workbook } = await import("exceljs");
      const workbook = new Workbook();
      const buffer = await file.arrayBuffer();
      await workbook.xlsx.load(buffer);

      const metaSheet = workbook.getWorksheet(TAYA_META_SHEET);
      const metaMarked =
        metaSheet && excelCellText(metaSheet.getCell("A1").value) === TAYA_META_MARKER;
      const metadataIds = new Map<string, string>();
      const metadataTitles = new Map<string, string>();
      const metadataAngles = new Map<string, string>();
      if (metaMarked && metaSheet) {
        for (let rowNumber = 3; rowNumber <= metaSheet.actualRowCount; rowNumber += 1) {
          const row = metaSheet.getRow(rowNumber);
          const stableId = excelCellText(row.getCell(1).value);
          const sheetName = excelCellText(row.getCell(5).value);
          const excelRow = excelCellText(row.getCell(6).value);
          if (stableId && sheetName && excelRow) {
            const metadataKey = `${sheetName}::${excelRow}`;
            metadataIds.set(metadataKey, stableId);
            metadataTitles.set(
              metadataKey,
              excelCellText(row.getCell(7).value),
            );
            const angleName = excelCellText(row.getCell(8).value);
            if (angleName) metadataAngles.set(sheetName, angleName);
          }
        }
      }

      const importedRecords: ExpertRecord[] = [];
      const supportedSheetNames: string[] = [];
      workbook.worksheets.forEach((sheet) => {
        if (sheet.name === TAYA_META_SHEET) return;
        const headers = EXCEL_HEADERS.map((_, index) =>
          excelCellText(sheet.getCell(2, index + 3).value),
        );
        const supported = EXCEL_HEADERS.every(
          (header, index) => headers[index] === header,
        );
        if (!supported) return;

        const metadataSheetName = excelCellText(sheet.name);
        const angleName = metadataAngles.get(metadataSheetName) || sheet.name;
        supportedSheetNames.push(angleName);
        for (let rowNumber = 3; rowNumber <= sheet.actualRowCount; rowNumber += 1) {
          const values = EXCEL_HEADERS.map((_, index) =>
            excelCellText(sheet.getCell(rowNumber, index + 3).value),
          );
          if (!values.some(Boolean)) continue;
          const recordBase = {
            number: values[0],
            name: values[1],
            company: values[2],
            title: metadataTitles.get(`${metadataSheetName}::${rowNumber}`) ?? "",
            relevantExperience: removeAvailabilityPlaceholder(values[3]),
            employmentHistory: removeAvailabilityPlaceholder(values[4]),
            introduction: removeAvailabilityPlaceholder(values[5]),
            screening: removeAvailabilityPlaceholder(values[6]),
            fee: values[7],
            availability: removeAvailabilityPlaceholder(values[8]),
          };
          const metadataKey = `${metadataSheetName}::${rowNumber}`;
          importedRecords.push({
            id: `import-${sheet.name}-${rowNumber}-${Date.now()}`,
            stableId:
              metadataIds.get(metadataKey) ?? createStableId(),
            ...recordBase,
            sheetName: angleName,
            sheetNames: [angleName],
            warnings: calculateWarnings(recordBase),
          });
        }
      });

      const creatorMatches = comparableText(workbook.creator ?? "").includes(
        "taya expert list builder",
      );
      if (!supportedSheetNames.length || (!metaMarked && !creatorMatches)) {
        throw new Error("Unsupported Taya workbook");
      }

      const consolidatedRecords = consolidateImportedRecords(importedRecords);
      setExistingRecords(consolidatedRecords);
      setRecords(consolidatedRecords);
      setImportedWorkbook({
        fileName: file.name,
        sheetNames: supportedSheetNames,
      });
      setCustomSheets(supportedSheetNames);
      setConfirmedSheets([]);
      setSheetMode("custom");
      setComparisonItems([]);
      setRetainedCount(consolidatedRecords.length);
      setFileName(
        `${file.name.replace(/\.xlsx$/i, "") || "Expert_List"}_updated.xlsx`,
      );
      setMessage(
        `${t.uploadedExcel}: ${file.name} · ${consolidatedRecords.length} ${t.experts}`,
      );
      setMessageType("success");
    } catch (error) {
      console.error(error);
      setExistingRecords([]);
      setRecords([]);
      setImportedWorkbook(null);
      setComparisonItems([]);
      setRetainedCount(0);
      setMessage(t.invalidExcel);
      setMessageType("error");
    } finally {
      setReadingExcel(false);
    }
  }

  function pasteProProfiles(event: React.ClipboardEvent<HTMLTextAreaElement>) {
    const html = event.clipboardData.getData("text/html");
    if (!html) return;
    const plain = event.clipboardData.getData("text/plain");
    const document = new DOMParser().parseFromString(html, "text/html");
    const recovered = chooseProfileClipboardText(plain, clipboardNodeToText(document.body));
    if (recovered === plain) return;
    event.preventDefault();
    const input = event.currentTarget;
    const start = input.selectionStart;
    const end = input.selectionEnd;
    setRaw((current) => current.slice(0, start) + recovered + current.slice(end));
    window.setTimeout(() => input.setSelectionRange(start + recovered.length, start + recovered.length), 0);
  }

  function runParser() {
    const groups = splitGroupedExpertInput(raw);
    let blockIndex = 0;
    const groupedRecords = groups.flatMap((group) => group.blocks.flatMap((block) => {
      const record = parseExpert(block, blockIndex++, { defaultFeeCredits: 1 });
      return record ? [{ ...record, sheetName: group.name, sheetNames: [group.name] }] : [];
    }));
    const parsed = consolidateImportedRecords(groupedRecords);
    if (!parsed.length) {
      setMessage(t.parseError);
      setMessageType("error");
      return;
    }

    if (workflowMode === "update") {
      if (!importedWorkbook || !existingRecords.length) {
        setMessage(t.uploadRequired);
        setMessageType("error");
        return;
      }
      const comparison = compareWithExisting(
        parsed,
        existingRecords,
        customSheets[0] || "Expert List",
      );
      const merged = comparison.mergedRecords.map((record) => {
        if (!groups.some((group) => group.label !== "Expert List")) return record;
        const match = comparison.comparisons.find((item) => item.existingId === record.id || item.latest.id === record.id);
        const incoming = match && parsed.find((item) => item.id === match.latest.id);
        return incoming ? { ...record, sheetName: incoming.sheetName, sheetNames: getRecordSheetNames(incoming) } : record;
      });
      setRecords(merged);
      const populatedNames = new Set(merged.flatMap(getRecordSheetNames));
      setCustomSheets([...new Set([...parsed.flatMap(getRecordSheetNames).filter((name) => populatedNames.has(name)), ...customSheets.filter((name) => populatedNames.has(name)), ...populatedNames])]);
      setConfirmedSheets([]);
      setComparisonItems(comparison.comparisons);
      setRetainedCount(comparison.retainedCount);
      setSheetMode("custom");
      setMessage(t.updateParsed);
    } else {
      setRecords(parsed);
      setCustomSheets([...new Set(parsed.flatMap(getRecordSheetNames))]);
      setConfirmedSheets([]);
      setSheetMode("custom");
      setComparisonItems([]);
      setRetainedCount(0);
      setMessage(
        expertLanguage === "en"
          ? `${parsed.length} ${t.parsed}`
          : `${parsed.length}${t.parsed}`,
      );
      if (groups[0]?.untitled && groups.length > 1) {
        const note = expertLanguage === "zh" ? "开头没有分组标题，第一组暂用 Expert List，请修改并确认名称。" : expertLanguage === "ja" ? "先頭に見出しがないため、最初のグループはExpert Listです。名前を変更して確認してください。" : "The first group has no heading and uses Expert List. Edit and confirm its name.";
        setMessage(`${parsed.length} ${t.parsed} ${note}`);
      }
    }
    setMessageType("success");
    window.setTimeout(
      () => document.getElementById("results")?.scrollIntoView({ behavior: "smooth" }),
      50,
    );
  }

  function clearAll() {
    setRaw("");
    setRecords([]);
    setExistingRecords([]);
    setComparisonItems([]);
    setRetainedCount(0);
    setImportedWorkbook(null);
    setSheetMode("custom");
    setSingleSheetName("Expert List");
    setCustomSheets(["Expert List"]);
    setConfirmedSheets([]);
    setIncludeExpertSummary(false);
    setIncludeUpdateSummary(false);
    setUpdateSummaryLanguage("ja");
    setMessage("");
    setMessageType("");
  }

  function toggleComparisonChange(itemId: string, field: DataField) {
    const item = comparisonItems.find((candidate) => candidate.id === itemId);
    const change = item?.changes.find((candidate) => candidate.field === field);
    if (!item || !change || !item.existingId) return;
    const nextUseLatest = !change.useLatest;

    setComparisonItems((current) =>
      current.map((candidate) =>
        candidate.id === itemId
          ? {
              ...candidate,
              changes: candidate.changes.map((candidateChange) =>
                candidateChange.field === field
                  ? { ...candidateChange, useLatest: nextUseLatest }
                  : candidateChange,
              ),
            }
          : candidate,
      ),
    );
    setRecords((current) =>
      current.map((record) => {
        if (record.id !== item.existingId) return record;
        const next = {
          ...record,
          [field]: nextUseLatest ? change.newValue : change.oldValue,
        };
        return { ...next, warnings: calculateWarnings(next) };
      }),
    );
  }

  function setAllComparisonChanges(useLatest: boolean) {
    setComparisonItems((current) =>
      current.map((item) => ({
        ...item,
        changes: item.changes.map((change) => ({ ...change, useLatest })),
      })),
    );
    setRecords((current) =>
      current.map((record) => {
        const item = comparisonItems.find(
          (candidate) => candidate.existingId === record.id,
        );
        if (!item?.changes.length) return record;
        const next = { ...record };
        item.changes.forEach((change) => {
          next[change.field] = useLatest ? change.newValue : change.oldValue;
        });
        return { ...next, warnings: calculateWarnings(next) };
      }),
    );
  }

  function updateRecord(
    id: string,
    field: DataField,
    value: string,
  ) {
    setRecords((current) =>
      current.map((record) => {
        if (record.id !== id) return record;
        const next = { ...record, [field]: value };
        return { ...next, warnings: calculateWarnings(next) };
      }),
    );
  }

  function deleteCustomSheet(sheetName: string) {
    const hasExperts = records.some((record) =>
      getRecordSheetNames(record).includes(sheetName),
    );
    if (hasExperts || customSheets.length <= 1) return;
    setCustomSheets((current) => current.filter((name) => name !== sheetName));
  }

  function invalidateSheetName(name: string) {
    setConfirmedSheets((current) => current.filter((item) => item !== name));
  }

  function renameProSheet(name: string, requested: string, confirm: boolean) {
    if (!requested.trim()) return;
    const used = new Set([...RESERVED_SHEET_NAMES, ...customSheets.filter((item) => item !== name)].map((item) => item.toLowerCase()));
    const next = allocateAngleName(requested, used);
    setCustomSheets((current) => current.map((item) => item === name ? next : item));
    setRecords((current) => current.map((record) => {
      const names = getRecordSheetNames(record).map((item) => item === name ? next : item);
      return { ...record, sheetName: names[0], sheetNames: names };
    }));
    setConfirmedSheets((current) => [...current.filter((item) => item !== name && item !== next), ...(confirm ? [next] : [])]);
  }

  function addProSheet(requested: string) {
    const next = allocateAngleName(requested, new Set([...RESERVED_SHEET_NAMES, ...customSheets].map((item) => item.toLowerCase())));
    setCustomSheets((current) => [...current, next]);
  }

  function applyProSelection(name: string, selected: string[], mode: "move" | "copy") {
    const next = applySheetSelection(records, name, selected, mode);
    setRecords(next);
    setCustomSheets((current) => [...new Set([...current, ...next.flatMap(getRecordSheetNames)])]);
  }

  function changeProLayout(layout: "single" | "perExpert") {
    const used = new Set(RESERVED_SHEET_NAMES.map((name) => name.toLowerCase()));
    const sharedName = allocateAngleName(singleSheetName, used);
    const next = records.map((record, index) => {
      const name = layout === "single" ? sharedName : allocateAngleName(`${record.number || `#${index + 1}`} ${record.name || "Expert"}`, used);
      return { ...record, sheetName: name, sheetNames: [name] };
    });
    setRecords(next);
    setCustomSheets([...new Set(next.map((record) => record.sheetName))]);
    setSheetMode("custom");
    setConfirmedSheets([]);
  }

  async function exportExcel() {
    if (!records.length) {
      setMessage(t.exportEmpty);
      setMessageType("error");
      return;
    }

    if (!sheetsAreConfirmed(customSheets, confirmedSheets)) {
      setMessage(expertLanguage === "zh" ? "请先确认所有 Sheet 名称。" : expertLanguage === "ja" ? "すべてのSheet名を確認してください。" : "Confirm every sheet name before exporting.");
      setMessageType("error");
      return;
    }
    setExporting(true);
    setMessage("");
    try {
      const { Workbook } = await import("exceljs");
      const workbook = new Workbook();
      workbook.creator = "Taya Expert List Builder";
      workbook.created = new Date();
      workbook.modified = new Date();
      workbook.title = "Taya Tool Expert List";
      workbook.subject = "Taya Tool supported expert list template";

      const sheetGroups = groupRecordsForSheets(
        records,
        sheetMode,
        singleSheetName,
        customSheets,
      );
      const usedSheetNames = new Set<string>();
      const metaRows: string[][] = [];
      const resolvedSheetNames = new Map<string, string[]>();
      const expertLinkTargets = new Map<string, string>();

      let expertSummarySheet: ReturnType<typeof workbook.addWorksheet> | null =
        null;
      if (includeExpertSummary) {
        const expertSummarySheetName = uniqueSheetName(
          "Expert Summary",
          usedSheetNames,
        );
        expertSummarySheet = workbook.addWorksheet(expertSummarySheetName, {
          views: [
            {
              state: "frozen",
              ySplit: 4,
              showGridLines: false,
            },
          ],
        });
        [14, 27, 36, 72, 31].forEach((width, index) => {
          const column = expertSummarySheet?.getColumn(index + 1);
          if (column) column.width = width;
        });

        expertSummarySheet.mergeCells("A1:E1");
        const expertSummaryTitle = expertSummarySheet.getCell("A1");
        expertSummaryTitle.value = "Expert Summary";
        expertSummaryTitle.font = {
          name: "Yu Gothic",
          size: 16,
          bold: true,
          color: { argb: "FFF1F5F9" },
        };
        expertSummaryTitle.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FF0B1E2D" },
        };
        expertSummaryTitle.alignment = {
          vertical: "middle",
          horizontal: "left",
        };
        expertSummarySheet.getRow(1).height = 34;

        expertSummarySheet.mergeCells("A2:B2");
        expertSummarySheet.mergeCells("C2:E2");
        expertSummarySheet.getCell("A2").value = `Generated on: ${new Date().toLocaleDateString("en-GB")}`;
        expertSummarySheet.getCell("C2").value = `Experts: ${records.length}`;
        [
          expertSummarySheet.getCell("A2"),
          expertSummarySheet.getCell("C2"),
        ].forEach((cell) => {
          cell.font = {
            name: "Yu Gothic",
            size: 10,
            color: { argb: "FF536271" },
          };
          cell.alignment = { vertical: "middle", horizontal: "left" };
        });
        expertSummarySheet.getRow(2).height = 24;

        ["番号", "Expert Name", "Company", "Current Title", "Sheet"].forEach(
          (header, index) => {
            const cell = expertSummarySheet?.getCell(4, index + 1);
            if (!cell) return;
            cell.value = header;
            cell.font = {
              name: "Yu Gothic",
              size: 10,
              bold: true,
              color: { argb: "FF102A3A" },
            };
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFDBE9F7" },
            };
            cell.alignment = {
              vertical: "middle",
              horizontal: "left",
              wrapText: true,
            };
            cell.border = {
              bottom: { style: "medium", color: { argb: "FF1F3A4D" } },
            };
          },
        );
        expertSummarySheet.getRow(4).height = 30;
      }

      if (
        workflowMode === "update" &&
        includeUpdateSummary &&
        comparisonItems.length > 0
      ) {
        const summaryText = updateSummaryText[updateSummaryLanguage];
        const summarySheetName = uniqueSheetName(
          summaryText.sheetName,
          usedSheetNames,
        );
        const summarySheet = workbook.addWorksheet(summarySheetName, {
          views: [
            {
              state: "frozen",
              ySplit: 7,
              showGridLines: false,
            },
          ],
        });

        [16, 13, 25, 30, 42, 72].forEach((width, index) => {
          summarySheet.getColumn(index + 1).width = width;
        });

        summarySheet.mergeCells("A1:F1");
        const summaryTitle = summarySheet.getCell("A1");
        summaryTitle.value = summaryText.title;
        summaryTitle.font = {
          name: "Yu Gothic",
          size: 16,
          bold: true,
          color: { argb: "FFF1F5F9" },
        };
        summaryTitle.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FF0B1E2D" },
        };
        summaryTitle.alignment = { vertical: "middle", horizontal: "left" };
        summarySheet.getRow(1).height = 34;

        summarySheet.mergeCells("A2:C2");
        summarySheet.mergeCells("D2:F2");
        summarySheet.getCell("A2").value = `${summaryText.generatedOn}: ${new Date().toLocaleDateString(updateSummaryLanguage === "ja" ? "ja-JP" : "en-GB")}`;
        summarySheet.getCell("D2").value = `${summaryText.sourceFile}: ${importedWorkbook?.fileName ?? "—"}`;
        [summarySheet.getCell("A2"), summarySheet.getCell("D2")].forEach(
          (cell) => {
            cell.font = { name: "Yu Gothic", size: 10, color: { argb: "FF536271" } };
            cell.alignment = { vertical: "middle", horizontal: "left" };
          },
        );
        summarySheet.getRow(2).height = 24;

        const countCells = [
          ["A4", summaryText.statuses.new, "B4", updateSummaryStats.new],
          ["C4", summaryText.statuses.updated, "D4", updateSummaryStats.updated],
          ["E4", summaryText.statuses.unchanged, "F4", updateSummaryStats.unchanged],
          ["A5", summaryText.statuses.retained, "B5", updateSummaryStats.retained],
          ["C5", summaryText.statuses.removed, "D5", updateSummaryStats.removed],
        ] as const;
        countCells.forEach(([labelCell, label, valueCell, value]) => {
          summarySheet.getCell(labelCell).value = label;
          summarySheet.getCell(valueCell).value = value;
          summarySheet.getCell(labelCell).font = {
            name: "Yu Gothic",
            size: 10,
            bold: true,
            color: { argb: "FF536271" },
          };
          summarySheet.getCell(valueCell).font = {
            name: "Yu Gothic",
            size: 12,
            bold: true,
            color: { argb: "FF102A3A" },
          };
          summarySheet.getCell(labelCell).fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFF1F5F9" },
          };
          summarySheet.getCell(valueCell).fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFF1F5F9" },
          };
        });

        const summaryHeaders = [
          summaryText.status,
          summaryText.number,
          summaryText.name,
          summaryText.company,
          summaryText.updatedItems,
          summaryText.details,
        ];
        summaryHeaders.forEach((header, index) => {
          const cell = summarySheet.getCell(7, index + 1);
          cell.value = header;
          cell.font = {
            name: "Yu Gothic",
            size: 10,
            bold: true,
            color: { argb: "FF102A3A" },
          };
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFDBE9F7" },
          };
          cell.alignment = { vertical: "middle", horizontal: "left" };
          cell.border = {
            bottom: { style: "medium", color: { argb: "FF1F3A4D" } },
          };
        });
        summarySheet.getRow(7).height = 30;

        const statusFills: Record<UpdateSummaryStatus, string> = {
          new: "FFDDF4E8",
          updated: "FFFFE9C7",
          unchanged: "FFEAF0F5",
          retained: "FFEAF0F5",
          removed: "FFFFE1E1",
        };
        updateSummaryEntries.forEach((entry, index) => {
          const rowNumber = index + 8;
          const values = [
            summaryText.statuses[entry.status],
            entry.number,
            entry.name,
            entry.company,
            entry.changes
              .map((change) => summaryText.fields[change.field])
              .join(" / ") || "—",
            updateSummaryDetails(entry, updateSummaryLanguage),
          ];
          values.forEach((value, valueIndex) => {
            const cell = summarySheet.getCell(rowNumber, valueIndex + 1);
            cell.value = value;
            cell.font = {
              name: "Yu Gothic",
              size: 10,
              bold: valueIndex === 0,
              color: { argb: "FF17212B" },
            };
            cell.alignment = {
              vertical: "top",
              horizontal: "left",
              wrapText: true,
            };
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: {
                argb:
                  valueIndex === 0
                    ? statusFills[entry.status]
                    : index % 2 === 0
                      ? "FFFFFFFF"
                      : "FFF5F8FB",
              },
            };
            cell.border = {
              bottom: { style: "thin", color: { argb: "FFD0D9E2" } },
            };
          });
          summarySheet.getRow(rowNumber).height = Math.min(
            110,
            Math.max(34, 24 + entry.changes.length * 14),
          );
        });
        summarySheet.autoFilter = {
          from: "A7",
          to: `F${updateSummaryEntries.length + 7}`,
        };
        summarySheet.headerFooter.oddFooter =
          "&LGenerated by Taya Tool&CPage &P / &N";
      }

      sheetGroups.forEach((group) => {
      const sheetName = uniqueSheetName(group.name, usedSheetNames);
      const sheet = workbook.addWorksheet(sheetName, {
        views: [
          {
            state: "frozen",
            xSplit: 2,
            ySplit: 2,
            showGridLines: false,
          },
        ],
        pageSetup: {
          orientation: "landscape",
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 0,
          margins: {
            left: 0.25,
            right: 0.25,
            top: 0.5,
            bottom: 0.5,
            header: 0.2,
            footer: 0.2,
          },
        },
      });

      const widths = [8.63, 8.63, 15.5, 23.13, 21.5, 40.75, 43.38, 43.38, 75.38, 27, 45.13];
      widths.forEach((width, index) => {
        sheet.getColumn(index + 1).width = width;
      });

      sheet.mergeCells("C1:K1");
      const titleCell = sheet.getCell("C1");
      titleCell.value = `${group.name}  |  ${new Date().toLocaleDateString("ja-JP")}`;
      titleCell.font = {
        name: "Yu Gothic",
        size: 14,
        bold: true,
        color: { argb: "FFF1F5F9" },
      };
      titleCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0B1E2D" } };
      titleCell.alignment = { vertical: "middle", horizontal: "left", wrapText: true };
      sheet.getRow(1).height = Math.min(120, Math.max(30, 12 + Math.ceil(group.name.length / 90) * 18));

      EXCEL_HEADERS.forEach((header, index) => {
        const cell = sheet.getCell(2, index + 3);
        cell.value = header;
        cell.font = { name: "Yu Gothic", size: 11, bold: true, color: { argb: "FF102A3A" } };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDBE9F7" } };
        cell.alignment = { vertical: "middle", horizontal: "left", wrapText: true };
        cell.border = {
          bottom: { style: "medium", color: { argb: "FF1F3A4D" } },
        };
      });
      sheet.getRow(2).height = 34;

      group.records.forEach((record, index) => {
        resolvedSheetNames.set(record.id, [
          ...new Set([...(resolvedSheetNames.get(record.id) ?? []), group.name]),
        ]);
        const rowNumber = index + 3;
        if (!expertLinkTargets.has(record.id)) {
          const escapedSheetName = sheetName.replace(/'/g, "''");
          expertLinkTargets.set(record.id, `#'${escapedSheetName}'!D${rowNumber}`);
        }
        const values = [
          record.number,
          record.name,
          record.company,
          record.relevantExperience,
          record.employmentHistory,
          record.introduction,
          record.screening,
          record.fee,
          record.availability,
        ];
        values.forEach((value, valueIndex) => {
          const cell = sheet.getCell(rowNumber, valueIndex + 3);
          cell.value = value;
          cell.font = { name: "Yu Gothic", size: 10, color: { argb: "FF17212B" } };
          cell.alignment = { vertical: "top", horizontal: "left", wrapText: true };
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: index % 2 === 0 ? "FFFFFFFF" : "FFF5F8FB" },
          };
          cell.border = {
            bottom: { style: "thin", color: { argb: "FFD0D9E2" } },
          };
        });
        sheet.getRow(rowNumber).height = estimatedRowHeight(values);
        metaRows.push([
          record.stableId || createStableId(),
          record.number,
          record.name,
          record.company,
          sheetName,
          String(rowNumber),
          record.title,
          group.name,
        ]);
      });

      sheet.autoFilter = {
        from: "C2",
        to: `K${group.records.length + 2}`,
      };
      sheet.headerFooter.oddFooter = "&LGenerated by Taya Expert List Builder&CPage &P / &N";
      });

      if (expertSummarySheet) {
        records.forEach((record, index) => {
          const rowNumber = index + 5;
          const values = [
            record.number,
            record.name,
            record.company,
            record.title,
            (resolvedSheetNames.get(record.id) ?? getRecordSheetNames(record)).join(" / "),
          ];
          values.forEach((value, valueIndex) => {
            const cell = expertSummarySheet?.getCell(
              rowNumber,
              valueIndex + 1,
            );
            if (!cell) return;
            cell.value = value;
            cell.font = {
              name: "Yu Gothic",
              size: 10,
              color: { argb: "FF17212B" },
            };
            cell.alignment = {
              vertical: "top",
              horizontal: "left",
              wrapText: true,
            };
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: {
                argb: index % 2 === 0 ? "FFFFFFFF" : "FFF5F8FB",
              },
            };
            cell.border = {
              bottom: { style: "thin", color: { argb: "FFD0D9E2" } },
            };
          });
          const summaryRow = expertSummarySheet?.getRow(rowNumber);
          if (summaryRow) {
            summaryRow.height = Math.min(
              100,
              Math.max(32, 24 + Math.ceil(record.title.length / 70) * 14),
            );
          }
        });
        expertSummarySheet.autoFilter = {
          from: "A4",
          to: `E${records.length + 4}`,
        };
        expertSummarySheet.headerFooter.oddFooter =
          "&LGenerated by Taya Tool&CPage &P / &N";
      }

      const metaSheet = workbook.addWorksheet(TAYA_META_SHEET);
      metaSheet.state = "veryHidden";
      metaSheet.addRow([TAYA_META_MARKER, "1.5"]);
      metaSheet.addRow(["Stable ID", "Number", "Name", "Company", "Sheet", "Row", "Title", "Angle"]);
      metaRows.forEach((row) => metaSheet.addRow(row));

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer as BlobPart], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = safeFileName(fileName);
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1500);
      setMessage(t.exported);
      setMessageType("success");
    } catch (error) {
      console.error(error);
      setMessage(t.exportError);
      setMessageType("error");
    } finally {
      setExporting(false);
    }
  }

  if (activeTool === "navi") {
    return (
      <>
        <NaviPanel
          theme={theme}
          language={language}
          onToggleTheme={changeTheme}
          onLanguageChange={changeLanguage}
          navigation={<ToolSwitcher active="navi" onSelect={setActiveTool} />}
        />
      </>
    );
  }

  if (activeTool === "email") {
    return <EmailTemplatePanel theme={theme} language={language} onToggleTheme={changeTheme} onLanguageChange={changeLanguage} navigation={<ToolSwitcher active="email" onSelect={setActiveTool} />} />;
  }

  if (activeTool === "slack") {
    return (
      <>
        <SlackFormatterPanel
          theme={theme}
          language={language}
          onToggleTheme={changeTheme}
          onLanguageChange={changeLanguage}
          onSelectTool={setActiveTool}
        />
      </>
    );
  }

  if (activeTool === "teams") {
    return (
      <>
        <TeamsFormatterPanel
          theme={theme}
          language={language}
          onToggleTheme={changeTheme}
          onLanguageChange={changeLanguage}
          onSelectTool={setActiveTool}
        />
      </>
    );
  }

  const longFields: Array<keyof Pick<
    ExpertRecord,
    | "title"
    | "relevantExperience"
    | "employmentHistory"
    | "introduction"
    | "screening"
    | "availability"
  >> = [
    "title",
    "relevantExperience",
    "employmentHistory",
    "introduction",
    "screening",
    "availability",
  ];

  return (
    <main className="app-shell">
      <div className="container">
        <header className="topbar">
          <div>
            <div className="eyebrow">TAYA TOOL</div>
            <h1>
              Excel Pro <span>{t.version}</span>
            </h1>
            <p className="subtitle">{expertLanguage === "zh" ? "创建和更新专家 Excel 名单，自动分 Sheet、确认名称、移动或复制专家。" : expertLanguage === "ja" ? "エキスパートのExcel作成・更新、自動Sheet分け、名前確認、移動／コピー。" : "Create and update expert lists with automatic sheets, confirmed names and expert move/copy."}</p>
          </div>
          <div className="controls">
            <label className="sr-only" htmlFor="language">
              Language
            </label>
            <select
              id="language"
              value={language}
              onChange={(event) =>
                changeLanguage(event.target.value as NaviLanguage)
              }
            >
              <option value="en">English</option>
              <option value="ja">日本語</option>
              <option value="zh_cn">中文（简体）</option>
              <option value="zh_tw">中文（繁體）</option>
              <option value="mn">Монгол</option>
            </select>
            <button className="theme-toggle" type="button" onClick={changeTheme} aria-label="Toggle theme">
              {theme === "light" ? "🌙" : "☀️"}
            </button>
          </div>
        </header>

        <ToolSwitcher active={activeTool} onSelect={setActiveTool} />

        <div className="privacy-note">
          <span aria-hidden="true">🔒</span>
          {t.privacy}
        </div>

        <div className="workflow-tabs" role="tablist" aria-label="Excel workflow">
          <button
            className={workflowMode === "create" ? "is-active" : ""}
            type="button"
            role="tab"
            aria-selected={workflowMode === "create"}
            onClick={() => switchWorkflowMode("create")}
          >
            <span>＋</span>
            {t.modeCreate}
          </button>
          <button
            className={workflowMode === "update" ? "is-active" : ""}
            type="button"
            role="tab"
            aria-selected={workflowMode === "update"}
            onClick={() => switchWorkflowMode("update")}
          >
            <span>↻</span>
            {t.modeUpdate}
          </button>
        </div>

        <section className="card">
          <div className="section-heading">
            <div>
              <h2>{workflowMode === "update" ? t.latestInfoTitle : t.inputTitle}</h2>
              <p>{workflowMode === "update" ? t.latestInfoHelp : t.inputHelp}</p>
              <p>{expertLanguage === "zh"
                ? "Previous Comments、Comments、Past Experience 会归入 Screening。未显示加价标记时按 1 credit；1.5x 等倍率按对应 credits 记录，明确标出的货币金额保留原值。"
                : expertLanguage === "ja"
                  ? "Previous Comments・Comments・Past ExperienceはScreening欄にまとめます。追加倍率の表示がなければ1 credit、1.5x等は対応するcreditsとして記録し、通貨で明示された金額は保持します。"
                  : "Previous Comments, Comments and Past Experience go in Screening. No premium marker means 1 credit; 1.5x and other multipliers are recorded as credits. Explicit currency amounts are kept as provided."}</p>
            </div>
          </div>

          {workflowMode === "update" && (
            <div className={`upload-panel ${importedWorkbook ? "is-loaded" : ""}`}>
              <div className="upload-icon" aria-hidden="true">XL</div>
              <div className="upload-copy">
                <strong>{t.updateUploadTitle}</strong>
                <p>{t.updateUploadHelp}</p>
                {importedWorkbook && (
                  <div className="upload-summary">
                    <span>{importedWorkbook.fileName}</span>
                    <span>{existingRecords.length} {t.experts}</span>
                    <span>{importedWorkbook.sheetNames.length} Sheet</span>
                  </div>
                )}
              </div>
              <label className="file-picker">
                <input
                  type="file"
                  accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                  onChange={loadExistingExcel}
                  disabled={readingExcel}
                />
                {readingExcel ? t.readingExcel : t.chooseExcel}
              </label>
            </div>
          )}

          <label className="field-label" htmlFor="raw-experts">
            {t.rawLabel}
          </label>
          <textarea
            id="raw-experts"
            className="raw-input"
            value={raw}
            onChange={(event) => setRaw(event.target.value)}
            onPaste={pasteProProfiles}
            placeholder={t.rawPlaceholder}
            spellCheck={false}
          />

          <div className="button-row">
            <button className="button button-primary" type="button" onClick={runParser}>
              {t.parse}
            </button>
            <button className="button button-danger" type="button" onClick={clearAll}>
              {t.clear}
            </button>
          </div>

          {message && (
            <div className={`message ${messageType}`} role="status">
              {message}
            </div>
          )}
        </section>

        <section className="card" id="results">
          <div className="section-heading">
            <div>
              <h2>{t.resultTitle}</h2>
              <p>{t.resultHelp}</p>
            </div>
            {records.length > 0 && (
              <div className="stat-group">
                <span className="stat-pill success">
                  {records.length} {t.experts}
                </span>
                {warningCount > 0 && (
                  <span className="stat-pill warning">
                    {warningCount} {t.warning}
                  </span>
                )}
              </div>
            )}
          </div>

          {workflowMode === "update" && comparisonItems.length > 0 && (
            <div className="comparison-review">
              <div className="comparison-heading">
                <div>
                  <h3>{t.compareTitle}</h3>
                  <p>{t.compareHelp}</p>
                </div>
                <div className="comparison-actions">
                  <button
                    className="button button-secondary"
                    type="button"
                    onClick={() => setAllComparisonChanges(true)}
                  >
                    {t.acceptAll}
                  </button>
                  <button
                    className="button button-muted"
                    type="button"
                    onClick={() => setAllComparisonChanges(false)}
                  >
                    {t.keepAll}
                  </button>
                </div>
              </div>

              <div className="comparison-stats">
                <span className="comparison-stat new">{comparisonStats.new} {t.statusNew}</span>
                <span className="comparison-stat changed">{comparisonStats.changed} {t.statusChanged}</span>
                <span className="comparison-stat unchanged">{comparisonStats.unchanged} {t.statusUnchanged}</span>
                <span className="comparison-stat retained">{retainedCount} {t.statusRetained}</span>
              </div>

              <div className="comparison-list">
                {comparisonItems.map((item, index) => {
                  const statusLabel =
                    item.status === "new"
                      ? t.statusNew
                      : item.status === "changed"
                        ? t.statusChanged
                        : t.statusUnchanged;
                  return (
                    <details
                      className={`comparison-item ${item.status}`}
                      key={item.id}
                      open={item.status === "changed" && (comparisonItems.length <= 5 || index === 0)}
                    >
                      <summary>
                        <span className={`comparison-badge ${item.status}`}>{statusLabel}</span>
                        <strong>{item.latest.name || "Unnamed expert"}</strong>
                        <small>{item.latest.number} · {item.latest.company}</small>
                        <span className="chevron" aria-hidden="true">⌄</span>
                      </summary>

                      <div className="comparison-content">
                        {item.status === "new" && <p>{t.newExpertHelp}</p>}
                        {item.status === "unchanged" && <p>{t.unchangedHelp}</p>}
                        {item.changes.map((change) => (
                          <div className="change-row" key={change.field}>
                            <div className="change-field">{t.fields[change.field]}</div>
                            <div className="change-value old">
                              <span>{t.oldValue}</span>
                              <pre>{change.oldValue || "—"}</pre>
                            </div>
                            <div className="change-arrow" aria-hidden="true">→</div>
                            <div className="change-value latest">
                              <span>{t.newValue}</span>
                              <pre>{change.newValue}</pre>
                            </div>
                            <button
                              className={`change-choice ${change.useLatest ? "use-latest" : "use-old"}`}
                              type="button"
                              aria-pressed={change.useLatest}
                              onClick={() => toggleComparisonChange(item.id, change.field)}
                            >
                              {change.useLatest ? t.useLatest : t.useOld}
                            </button>
                          </div>
                        ))}
                      </div>
                    </details>
                  );
                })}
              </div>
            </div>
          )}

          {!records.length ? (
            <div className="empty-state">
              <div className="empty-icon">XL</div>
              <p>{t.noResults}</p>
            </div>
          ) : (
            <div className="expert-list">
              {records.map((record, index) => (
                <details
                  className="expert-panel"
                  key={record.id}
                >
                  <summary>
                    <span className="expert-index">{record.number || `#${index + 1}`}</span>
                    <span className="expert-summary">
                      <strong>{record.name || "Unnamed expert"}</strong>
                      <small>
                        {record.company || "Company not detected"}
                        {sheetMode === "custom" &&
                          ` · ${getRecordSheetNames(record).join(" / ")}`}
                      </small>
                    </span>
                    {record.warnings.length > 0 && (
                      <span className="warning-count">{record.warnings.length}</span>
                    )}
                    <span className="chevron" aria-hidden="true">⌄</span>
                  </summary>

                  <div className="expert-content">
                    {record.warnings.length > 0 && (
                      <div className="warning-box">
                        <strong>{t.warning}:</strong> {record.warnings.join(" / ")}
                      </div>
                    )}

                    <div className="short-fields">
                      {(["number", "name", "company", "fee"] as const).map((field) => (
                        <label key={field}>
                          <span>{t.fields[field]}</span>
                          <input
                            value={record[field]}
                            onChange={(event) => updateRecord(record.id, field, event.target.value)}
                          />
                        </label>
                      ))}
                    </div>

                    <div className="long-fields">
                      {longFields.map((field) => (
                        <label key={field}>
                          <span>{t.fields[field]}</span>
                          <textarea
                            className={field === "screening" ? "tall" : ""}
                            value={record[field]}
                            onChange={(event) => updateRecord(record.id, field, event.target.value)}
                          />
                        </label>
                      ))}
                    </div>

                    <button
                      className="text-danger"
                      type="button"
                      onClick={() => setRecords((current) => current.filter((item) => item.id !== record.id))}
                    >
                      {t.remove}
                    </button>
                  </div>
                </details>
              ))}
            </div>
          )}

          {records.length > 0 && <ProSheetOrganizer
            records={records} names={customSheets} confirmed={confirmedSheets} language={expertLanguage}
            onRename={renameProSheet} onInvalidate={invalidateSheetName} onAdd={addProSheet}
            onDelete={(name) => { deleteCustomSheet(name); invalidateSheetName(name); }}
            onSelection={applyProSelection} onLayout={changeProLayout}
          />}
        </section>

        <section className="card export-card">
          <div className="section-heading">
            <div>
              <h2>{t.exportTitle}</h2>
              <p>{t.exportHelp}</p>
            </div>
            <div className="excel-mark" aria-hidden="true">X</div>
          </div>
          <div
            className={`update-summary-option expert-summary-option ${includeExpertSummary ? "is-selected" : ""}`}
          >
            <label className="update-summary-toggle">
              <input
                type="checkbox"
                checked={includeExpertSummary}
                onChange={(event) =>
                  setIncludeExpertSummary(event.target.checked)
                }
              />
              <span>
                <strong>
{t.generateExpertSummary}
                </strong>
                <small>
                  {t.expertSummaryHelp}
                </small>
              </span>
            </label>

                <div className="expert-summary-example">
                  <span>{t.expertSummaryExample}</span>
                  <div className="expert-summary-example-scroll">
                    <table>
                      <thead>
                        <tr>
                          <th>番号</th>
                          <th>Expert Name</th>
                          <th>Company</th>
                          <th>Current Title</th>
                          <th>Sheet</th>
                        </tr>
                      </thead>
                      <tbody>
                        <tr>
                          <td>#1.1</td>
                          <td>Sample Expert</td>
                          <td>Example Company</td>
                          <td>Current Director of Operations</td>
                          <td>Expert List</td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>

          </div>
          {workflowMode === "update" && comparisonItems.length > 0 && (
            <div
              className={`update-summary-option ${includeUpdateSummary ? "is-selected" : ""}`}
            >
              <label className="update-summary-toggle">
                <input
                  type="checkbox"
                  checked={includeUpdateSummary}
                  onChange={(event) =>
                    setIncludeUpdateSummary(event.target.checked)
                  }
                />
                <span>
                  <strong>{t.generateUpdateSummary}</strong>
                  <small>{t.updateSummaryHelp}</small>
                </span>
              </label>

              {includeUpdateSummary && (
                <div className="update-summary-settings">
                  <fieldset>
                    <legend>{t.updateSummaryLanguage}</legend>
                    <label>
                      <input
                        type="radio"
                        name="update-summary-language"
                        value="ja"
                        checked={updateSummaryLanguage === "ja"}
                        onChange={() => setUpdateSummaryLanguage("ja")}
                      />
                      日本語
                    </label>
                    <label>
                      <input
                        type="radio"
                        name="update-summary-language"
                        value="en"
                        checked={updateSummaryLanguage === "en"}
                        onChange={() => setUpdateSummaryLanguage("en")}
                      />
                      English
                    </label>
                  </fieldset>
                  <div className="update-summary-confirmation" role="status">
                    <strong>✓ {t.updateSummaryReady}</strong>
                    <span>
                      {updateSummaryText[updateSummaryLanguage].statuses.new}: {updateSummaryStats.new}
                      {" · "}
                      {updateSummaryText[updateSummaryLanguage].statuses.updated}: {updateSummaryStats.updated}
                    </span>
                  </div>
                </div>
              )}
            </div>
          )}
          <div className="export-controls">
            <label>
              <span>{t.fileName}</span>
              <input value={fileName} onChange={(event) => setFileName(event.target.value)} />
            </label>
            <button
              className="button button-primary export-button"
              type="button"
              onClick={exportExcel}
              disabled={exporting || !records.length || !sheetsAreConfirmed(customSheets, confirmedSheets)}
            >
              {exporting ? t.exporting : t.export}
            </button>
          </div>
        </section>

        <footer>
          Taya Tool · Excel Pro
        </footer>
      </div>

    </main>
  );
}
