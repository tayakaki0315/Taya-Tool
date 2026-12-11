"use client";

import { useEffect, useMemo, useState } from "react";
import type { ReactNode } from "react";
import { buildNaviBatches, formatNaviKeywordGroup, naviUniq, NAVI_SPLIT_REGEX } from "../../lib/navi-search";
import type { NaviMode, NaviSearchBatch } from "../../lib/navi-search";

type NaviLanguage = "en" | "ja" | "zh_cn" | "zh_tw" | "mn";
type HistoryItem = { companies: string; mode: NaviMode; keywords: string[]; url: string; time: string };
const HISTORY_KEY = "tayaHistory_v34";
const MAX_GROUPS = 4;
const MAX_HISTORY = 10;

const naviTranslations = {
  en: {
    title: "Taya Navi",
    version: "v1.1",
    subtitle: "Build a LinkedIn Sales Navigator search URL from company and keyword groups.",
    privacy: "Everything is processed in your browser. Search history stays on this device.",
    company: "Company Names",
    companyPlaceholder: "Enter one company per line, or separate with commas…",
    mode: "Mode",
    past: "Former only (exclude current)",
    current: "Current only",
    both: "Current + former",
    keyword: "Keyword group",
    keywordPlaceholder: "Enter alternative keywords for this OR group…",
    remove: "Remove",
    add: "+ Add Keyword Group (AND)",
    generate: "Generate",
    open: "Open",
    copy: "Copy",
    copied: "Copied",
    clear: "Clear all",
    expandedCompanies: "Expanded Companies",
    expandedKeywords: "Expanded Keywords",
    generatedUrl: "Generated URL",
    noUrl: "Generate a search to see the URL here.",
    history: "Recent Searches",
    noHistory: "Your recent searches will appear here.",
    load: "Load",
    delete: "Delete",
    clearHistory: "Clear history",
    confirmClear: "Clear all inputs?",
    confirmHistory: "Clear all search history?",
    searchRequired: "Enter at least one company name or keyword.",
  },
  ja: {
    title: "Taya Navi",
    version: "v1.1",
    subtitle: "会社名とキーワードグループから、LinkedIn Sales Navigator の検索URLを作成します。",
    privacy: "すべてブラウザ内で処理され、検索履歴はこの端末だけに保存されます。",
    company: "会社名",
    companyPlaceholder: "1行に1社、またはカンマ区切りで入力してください…",
    mode: "会社フィルター",
    past: "元職のみ（現職を除外）",
    current: "現職のみ",
    both: "現職＋元職",
    keyword: "キーワードグループ",
    keywordPlaceholder: "同じORグループにするキーワードを入力してください…",
    remove: "削除",
    add: "キーワードグループ追加（AND）",
    generate: "検索URLを生成",
    open: "LinkedInを開く",
    copy: "URLをコピー",
    copied: "コピーしました",
    clear: "すべてクリア",
    expandedCompanies: "展開された会社名",
    expandedKeywords: "展開されたキーワード",
    generatedUrl: "生成されたURL",
    noUrl: "検索URLを生成すると、ここに表示されます。",
    history: "最近の検索",
    noHistory: "最近の検索がここに表示されます。",
    load: "読込",
    delete: "削除",
    clearHistory: "履歴を削除",
    confirmClear: "入力内容をすべてクリアしますか？",
    confirmHistory: "検索履歴をすべて削除しますか？",
    searchRequired: "会社名またはキーワードを1つ以上入力してください。",
  },
  zh_cn: {
    title: "Taya Navi",
    version: "v1.1",
    subtitle: "根据公司名称和关键词组，生成 LinkedIn Sales Navigator 搜索网址。",
    privacy: "所有内容仅在浏览器内处理，搜索记录只保存在当前设备。",
    company: "公司名称",
    companyPlaceholder: "每行输入一家公司，也可以用逗号分隔……",
    mode: "公司筛选方式",
    past: "仅过去任职（排除现职）",
    current: "仅现职",
    both: "现职＋过去任职",
    keyword: "关键词组",
    keywordPlaceholder: "输入属于同一个 OR 组的关键词……",
    remove: "删除",
    add: "添加关键词组（AND）",
    generate: "生成搜索网址",
    open: "打开 LinkedIn",
    copy: "复制网址",
    copied: "已复制",
    clear: "全部清空",
    expandedCompanies: "展开后的公司",
    expandedKeywords: "展开后的关键词",
    generatedUrl: "生成的网址",
    noUrl: "生成搜索后，网址会显示在这里。",
    history: "最近搜索",
    noHistory: "最近的搜索记录会显示在这里。",
    load: "载入",
    delete: "删除",
    clearHistory: "清空记录",
    confirmClear: "确定清空全部输入内容吗？",
    confirmHistory: "确定清空全部搜索记录吗？",
    searchRequired: "请至少输入一个公司名称或关键词。",
  },
  zh_tw: {
    title: "Taya Navi",
    version: "v1.1",
    subtitle: "根據公司名稱和關鍵字群組，產生 LinkedIn Sales Navigator 搜尋網址。",
    privacy: "所有內容僅在瀏覽器內處理，搜尋紀錄只保存在目前裝置。",
    company: "公司名稱",
    companyPlaceholder: "每行輸入一家公司，也可以用逗號分隔……",
    mode: "公司篩選方式",
    past: "僅過去任職（排除現職）",
    current: "僅現職",
    both: "現職＋過去任職",
    keyword: "關鍵字群組",
    keywordPlaceholder: "輸入屬於同一個 OR 群組的關鍵字……",
    remove: "刪除",
    add: "新增關鍵字群組（AND）",
    generate: "產生搜尋網址",
    open: "開啟 LinkedIn",
    copy: "複製網址",
    copied: "已複製",
    clear: "全部清除",
    expandedCompanies: "展開後的公司",
    expandedKeywords: "展開後的關鍵字",
    generatedUrl: "產生的網址",
    noUrl: "產生搜尋後，網址會顯示在這裡。",
    history: "最近搜尋",
    noHistory: "最近的搜尋紀錄會顯示在這裡。",
    load: "載入",
    delete: "刪除",
    clearHistory: "清除紀錄",
    confirmClear: "確定清除全部輸入內容嗎？",
    confirmHistory: "確定清除全部搜尋紀錄嗎？",
    searchRequired: "請至少輸入一個公司名稱或關鍵字。",
  },
  mn: {
    title: "Taya Navi",
    version: "v1.1",
    subtitle: "Компанийн нэр болон түлхүүр үгийн бүлгээс LinkedIn Sales Navigator хайлтын холбоос үүсгэнэ.",
    privacy: "Бүх боловсруулалт хөтөч дээр хийгдэж, хайлтын түүх зөвхөн энэ төхөөрөмжид хадгалагдана.",
    company: "Компанийн нэр",
    companyPlaceholder: "Нэг мөрөнд нэг компани эсвэл таслалаар тусгаарлана уу…",
    mode: "Компанийн шүүлтүүр",
    past: "Зөвхөн өмнөх (одоогийн ажлыг хасна)",
    current: "Зөвхөн одоогийн",
    both: "Одоогийн + өмнөх",
    keyword: "Түлхүүр үгийн бүлэг",
    keywordPlaceholder: "Нэг OR бүлгийн түлхүүр үгсийг оруулна уу…",
    remove: "Устгах",
    add: "Түлхүүр үгийн бүлэг нэмэх (AND)",
    generate: "Хайлт үүсгэх",
    open: "LinkedIn нээх",
    copy: "Холбоос хуулах",
    copied: "Хуулсан",
    clear: "Бүгдийг цэвэрлэх",
    expandedCompanies: "Задалсан компаниуд",
    expandedKeywords: "Задалсан түлхүүр үгс",
    generatedUrl: "Үүсгэсэн холбоос",
    noUrl: "Хайлт үүсгэсний дараа холбоос энд харагдана.",
    history: "Сүүлийн хайлтууд",
    noHistory: "Сүүлийн хайлтууд энд харагдана.",
    load: "Ачаалах",
    delete: "Устгах",
    clearHistory: "Түүх цэвэрлэх",
    confirmClear: "Бүх оруулгыг цэвэрлэх үү?",
    confirmHistory: "Бүх хайлтын түүхийг цэвэрлэх үү?",
    searchRequired: "Дор хаяж нэг компанийн нэр эсвэл түлхүүр үг оруулна уу.",
  },
} as const;

const batchCopy = {
  en: { batch: "Search batch", split: "Companies were split into shorter searches. Open each batch to cover the complete list.", former: "Former mode excludes current employees of the companies shown in each batch.", copyAll: "Copy all links", tooLong: "A company name or keyword group is too long. Shorten it and generate again.", historyUnavailable: "Searches are ready. History could not be saved on this device.", copyFailed: "Copy failed. Select the URL below to copy it.", companies: "companies" },
  ja: { batch: "検索グループ", split: "会社名を短い検索URLに分割しました。各グループを開くと全社を検索できます。", former: "元職モードでは、各グループ内の会社の現職者を除外します。", copyAll: "全URLをコピー", tooLong: "会社名またはキーワードが長すぎます。短くして再度生成してください。", historyUnavailable: "検索URLを生成しました。この端末に履歴を保存できませんでした。", copyFailed: "コピーできませんでした。下のURLを選択してコピーしてください。", companies: "社" },
  zh_cn: { batch: "搜索批次", split: "公司已自动分成较短的搜索链接。依次打开各批，即可覆盖全部公司。", former: "过去任职模式会排除每批所列公司的现职人员。", copyAll: "复制全部链接", tooLong: "某个公司名称或关键词组过长，请缩短后重新生成。", historyUnavailable: "搜索链接已生成，但当前设备无法保存搜索历史。", copyFailed: "复制失败，请选中下方网址复制。", companies: "家公司" },
  zh_tw: { batch: "搜尋批次", split: "公司已自動分成較短的搜尋連結。依次開啟各批，即可涵蓋全部公司。", former: "過去任職模式會排除每批所列公司的現職人員。", copyAll: "複製全部連結", tooLong: "某個公司名稱或關鍵字群組過長，請縮短後重新產生。", historyUnavailable: "搜尋連結已產生，但目前裝置無法儲存搜尋紀錄。", copyFailed: "複製失敗，請選取下方網址複製。", companies: "家公司" },
  mn: { batch: "Хайлтын бүлэг", split: "Компанийн жагсаалтыг богино холбоосуудад хуваалаа. Бүх бүлгийг нээнэ үү.", former: "Бүлэг бүрийн компаниудын одоогийн ажилтнуудыг хасна.", copyAll: "Бүх холбоосыг хуулах", tooLong: "Компанийн нэр эсвэл түлхүүр үг хэт урт байна. Богиносгоно уу.", historyUnavailable: "Холбоос бэлэн. Түүхийг хадгалж чадсангүй.", copyFailed: "Хуулж чадсангүй. Доорх холбоосыг сонгон хуулна уу.", companies: "компани" },
};

export function NaviPanel({ theme, language, onToggleTheme, onLanguageChange, navigation }: {
  theme: "light" | "dark"; language: NaviLanguage; onToggleTheme: () => void;
  onLanguageChange: (language: NaviLanguage) => void; navigation: ReactNode;
}) {
  const t = naviTranslations[language];
  const b = batchCopy[language];
  const [companies, setCompanies] = useState("");
  const [mode, setMode] = useState<NaviMode>("PAST");
  const [keywords, setKeywords] = useState([""]);
  const [batches, setBatches] = useState<NaviSearchBatch[]>([]);
  const [generatedSignature, setGeneratedSignature] = useState("");
  const [selectedBatch, setSelectedBatch] = useState(0);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [notice, setNotice] = useState("");
  const [noticeType, setNoticeType] = useState<"success" | "error">("success");
  const expandedCompanies = useMemo(() => naviUniq(companies.split(NAVI_SPLIT_REGEX)), [companies]);
  const expandedKeywords = useMemo(() => keywords.map(formatNaviKeywordGroup).filter(Boolean).map((group) => `(${group})`).join(" AND "), [keywords]);
  const signature = JSON.stringify([companies, mode, keywords]);
  const results = signature === generatedSignature ? batches : [];
  const url = results[selectedBatch]?.url || "";

  useEffect(() => {
    try {
      const parsed: unknown = JSON.parse(window.localStorage.getItem(HISTORY_KEY) || "[]");
      if (Array.isArray(parsed)) setHistory(parsed.filter((item) => item && typeof item.companies === "string" && Array.isArray(item.keywords) && item.keywords.every((value: unknown) => typeof value === "string") && typeof item.time === "string").slice(0, MAX_HISTORY));
    } catch { setHistory([]); }
  }, []);

  function persistHistory(next: HistoryItem[]) {
    setHistory(next);
    try { window.localStorage.setItem(HISTORY_KEY, JSON.stringify(next)); return true; }
    catch { return false; }
  }

  function generate() {
    if (!expandedCompanies.length && !expandedKeywords) { setNotice(t.searchRequired); setNoticeType("error"); return; }
    try {
      const next = buildNaviBatches(expandedCompanies, mode, expandedKeywords);
      setBatches(next); setGeneratedSignature(signature); setSelectedBatch(0);
      const saved = persistHistory([{ companies, mode, keywords, url: next[0].url, time: new Date().toLocaleString() }, ...history].slice(0, MAX_HISTORY));
      setNotice(saved ? "" : b.historyUnavailable); setNoticeType("success");
    } catch { setBatches([]); setNotice(b.tooLong); setNoticeType("error"); }
  }

  async function copyURL(value: string) {
    if (!value) return;
    try {
      if (navigator.clipboard?.writeText) await navigator.clipboard.writeText(value);
      else {
        const textarea = document.createElement("textarea"); textarea.value = value; textarea.style.position = "fixed"; textarea.style.opacity = "0";
        document.body.appendChild(textarea); textarea.select(); const copied = document.execCommand("copy"); textarea.remove(); if (!copied) throw new Error("COPY_FAILED");
      }
      setNotice(t.copied); setNoticeType("success");
    } catch { setNotice(b.copyFailed); setNoticeType("error"); }
  }

  function clearInputs() {
    if (!window.confirm(t.confirmClear)) return;
    setCompanies(""); setMode("PAST"); setKeywords([""]); setBatches([]); setNotice("");
  }

  function loadHistory(item: HistoryItem) {
    const nextMode = item.mode === "CURRENT" ? "CURRENT" : "PAST";
    const nextKeywords = item.keywords.length ? item.keywords.slice(0, MAX_GROUPS) : [""];
    setCompanies(item.companies); setMode(nextMode); setKeywords(nextKeywords);
    try {
      const terms = nextKeywords.map(formatNaviKeywordGroup).filter(Boolean).map((group) => `(${group})`).join(" AND ");
      setBatches(buildNaviBatches(naviUniq(item.companies.split(NAVI_SPLIT_REGEX)), nextMode, terms));
      setGeneratedSignature(JSON.stringify([item.companies, nextMode, nextKeywords])); setSelectedBatch(0); setNotice("");
    } catch { setBatches([]); setNotice(b.tooLong); setNoticeType("error"); }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function clearHistory() {
    if (!window.confirm(t.confirmHistory)) return;
    persistHistory([]);
  }

  return <main className="app-shell navi-classic-shell"><div className="container">
    <header className="navi-classic-topbar"><h2>Taya Navi v1.1</h2><div className="navi-classic-controls"><label className="sr-only" htmlFor="navi-language">Language</label><select id="navi-language" value={language} onChange={(event) => onLanguageChange(event.target.value as NaviLanguage)}><option value="en">English</option><option value="ja">日本語</option><option value="zh_cn">中文 (简体)</option><option value="zh_tw">中文 (繁體)</option><option value="mn">Монгол</option></select><button type="button" className="navi-classic-theme" onClick={onToggleTheme} aria-label={theme === "light" ? "Dark theme" : "Light theme"}>🌙 / ☀</button></div></header>
    {navigation}
    <section className="navi-classic-card"><label htmlFor="navi-companies"><b>{t.company}</b></label><textarea id="navi-companies" rows={4} value={companies} onChange={(event) => setCompanies(event.target.value)} />
      <label htmlFor="navi-mode"><b>{t.mode}</b></label><select id="navi-mode" value={mode} onChange={(event) => setMode(event.target.value as NaviMode)}><option value="PAST">{t.past}</option><option value="CURRENT">{t.current}</option></select><hr />
      {keywords.map((value, index) => <div className="navi-classic-group" key={index}><label htmlFor={`navi-keyword-${index}`}><b>{t.keyword} ({index + 1})</b></label><button className="navi-classic-remove" type="button" onClick={() => setKeywords((current) => current.filter((_, i) => i !== index))}>{t.remove}</button><textarea id={`navi-keyword-${index}`} rows={3} value={value} onChange={(event) => setKeywords((current) => current.map((item, i) => i === index ? event.target.value : item))} /></div>)}
      <button type="button" className="navi-classic-button" disabled={keywords.length >= MAX_GROUPS} onClick={() => setKeywords((current) => [...current, ""])}>{t.add}</button>
      <div className="navi-classic-actions"><button type="button" className="navi-classic-button generate" onClick={generate}>{t.generate}</button><button type="button" className="navi-classic-button open" disabled={!url} onClick={() => window.open(url, "_blank", "noopener,noreferrer")}>{t.open}</button><button type="button" className="navi-classic-button" disabled={!url} onClick={() => copyURL(url)}>{t.copy}</button><button type="button" className="navi-classic-button clear" onClick={clearInputs}>{t.clear}</button></div>
      {results.length > 1 && <div className="navi-classic-batches"><p>{b.split}</p>{mode === "PAST" && <small>{b.former}</small>}<label htmlFor="navi-batch">{b.batch}</label><select id="navi-batch" value={selectedBatch} onChange={(event) => setSelectedBatch(Number(event.target.value))}>{results.map((batch, index) => <option key={index} value={index}>{index + 1} / {results.length} · {batch.companies.length} {b.companies}</option>)}</select><p className="navi-batch-companies">{results[selectedBatch]?.companies.join(" · ")}</p><button type="button" className="navi-classic-button" onClick={() => copyURL(results.map((batch) => batch.url).join("\n"))}>{b.copyAll}</button></div>}
      {notice && <p className={`message ${noticeType}`} role="status">{notice}</p>}
    </section>
    <section className="navi-classic-card"><h3>{t.expandedCompanies}</h3><textarea readOnly rows={4} aria-label={t.expandedCompanies} value={expandedCompanies.join("\n")} /><h3>{t.expandedKeywords}</h3><textarea readOnly rows={3} aria-label={t.expandedKeywords} value={expandedKeywords} /></section>
    <section className="navi-classic-card"><h3>{t.history}</h3><div>{history.map((item, index) => <article className="navi-classic-history" key={`${item.time}-${index}`}><b>{item.time}</b><p>{item.companies || item.keywords.join(" · ")}</p><button type="button" className="navi-classic-button" onClick={() => loadHistory(item)}>{t.load}</button><button type="button" className="navi-classic-button" onClick={() => persistHistory(history.filter((_, i) => i !== index))}>{t.delete}</button></article>)}</div><button type="button" className="navi-classic-button clear" onClick={clearHistory}>{t.clearHistory}</button></section>
    <div className="navi-classic-footer">{url}</div>
  </div></main>;
}

