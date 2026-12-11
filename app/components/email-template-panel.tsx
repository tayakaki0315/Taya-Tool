"use client";

import { useEffect, useRef, useState } from "react";
import type { ClipboardEvent, ReactNode } from "react";
import { buildEmailTemplate, chooseEmailClipboardText, emailClipboardNodeToText, parseEmailTemplate, safeEmailUrl } from "../../lib/email-template";
import type { EmailAngle, EmailTemplateMode } from "../../lib/email-template";
import { copyEmailContent, emailHtmlToPlainText, emailIntroductionElements, emailIntroductionsHtml, formatEmailIntroductions, sanitizeEmailHtml, updateEmailBookingLink } from "../../lib/email-editor";

type Language = "en" | "ja" | "zh_cn" | "zh_tw" | "mn";
const en = {
  title: "Email Template", subtitle: "Introductions or availability, ready for your email.",
  privacy: "Profiles are processed in this browser only.", source: "1. Paste profiles", sourceHelp: "Paste the 4.1.0 profiles with angle headings. The original titles, dates and introductions are kept.",
  input: "Profiles from 4.1.0", placeholder: "A. Users (Japan c.10):\n\n#4.1 - Expert Name - Current Director at Example Hospital (04/2023 - Present)\n\nThis expert…\n\nEmployment History:…",
  pasteHelp: "Pasting from the original page also keeps Book Now links. Missing links can be added below.",
  generate: "Generate email template", regenerate: "Regenerate template", clear: "Clear", output: "2. Edit & copy", outputHelp: "Select text in the email to highlight it, change its color or edit it directly.",
  copy: "Copy email with formatting", plain: "Copy plain text", copied: "Copied — paste into your email with Ctrl+V / ⌘V.", copyError: "Copy was unavailable. Select all in the editor and use Ctrl+C / ⌘C.",
  empty: "Your email template will appear here.", error: "No profiles found. Include expert headers such as #4.1 - Name - Title.",
  editor: "Editable email template", bold: "Bold", italic: "Italic", underline: "Underline", yellow: "Yellow highlight", red: "Red text", fontColor: "Text color", highlightColor: "Highlight color", remove: "Clear formatting", undo: "Undo", redo: "Redo", select: "Select all", choose: "Select text in the email first.",
  links: "Book Now links", missing: "missing links", linkHelp: "Only real links from the source are included. Add a booking URL to any expert who needs one; existing text formatting is preserved.",
  angles: "angles", experts: "experts", edited: "Regenerating will replace your current edits.", dark: "Toggle theme", ready: "Template ready",
  selectIntroductions: "Select all introductions", copyIntroductions: "Copy introductions only", selectedIntroductions: "All introductions selected. Formatting applies to introductions only; Ctrl+C / ⌘C copies them together.", cancelSelection: "Clear selection", noIntroductions: "No introduction text to select.",
  mode: "Email contents", introMode: "Introductions", availabilityMode: "Name + Availability", nameOnly: "Name only (omit role and employment dates)",
  availabilityHelp: "Paste full profiles or just the expert headings and Availability sections. Schedules are kept with the correct expert.", availabilityPasteHelp: "Dates and times are kept as provided, without timezone conversion.", availabilityOutputHelp: "Each expert has a separate block for their heading and dates/times. You can edit and format it directly.",
  availabilityPlaceholder: "#1.1 - Expert Name - Former Director at Example Company\n\nAvailability:\nTime Zone: (GMT+09:00) Tokyo\nTuesday 1 December 11:00 AM - 4:00 PM\nThursday 3 December 11:00 AM - 1:00 PM, 7:00 PM - 9:00 PM",
  unavailable: "Availability not provided.", settingsChanged: "The output settings have changed. Regenerate to apply them to the email below.",
};
const translations = {
  en,
  ja: { ...en,
    mode: "メールに含める内容", introMode: "紹介文", availabilityMode: "名前＋Availability", nameOnly: "名前のみ（肩書き・在籍期間を省略）",
    availabilityHelp: "プロフィール全体、または専門家の見出しとAvailability部分を貼り付けてください。日時を専門家ごとに抽出します。", availabilityPasteHelp: "日付・時間帯は原文のまま保持し、時差変換は行いません。", availabilityOutputHelp: "専門家ごとの枠に、見出しと日時一覧をまとめます。文字色の変更や直接編集もできます。",
    unavailable: "日時は未提供です。", settingsChanged: "出力形式を変更しました。「作り直す」で下のメールに反映してください。",
    selectIntroductions: "紹介文を全選択", copyIntroductions: "紹介文のみコピー", selectedIntroductions: "紹介文をすべて選択中。書式は紹介文だけに適用されます。Ctrl+C / ⌘Cでまとめてコピーできます。", cancelSelection: "選択を解除", noIntroductions: "選択できる紹介文がありません。",
    subtitle: "紹介文やAvailabilityを、メールに貼り付けられる形に。", privacy: "入力内容はこのブラウザ内だけで処理されます。",
    source: "1. プロフィールを貼り付け", sourceHelp: "Angle見出しを含む4.1.0の情報を貼り付けてください。原文の肩書・在籍期間・紹介文を保持します。", input: "4.1.0のプロフィール", pasteHelp: "元のページから貼り付けるとBook Nowリンクも保持します。不足するリンクは後から追加できます。",
    generate: "メール用に作成", regenerate: "作り直す", clear: "クリア", output: "2. 編集・コピー", outputHelp: "メール内の文字を選択し、蛍光マーカー・文字色の変更や直接編集ができます。", copy: "書式付きでメールをコピー", plain: "テキストのみコピー", copied: "コピーしました。Ctrl+V / ⌘Vでメールに貼り付けてください。", copyError: "コピーできませんでした。編集欄で全選択してCtrl+C / ⌘Cをお使いください。",
    empty: "作成したメール用テンプレートがここに表示されます。", error: "プロフィールを認識できませんでした。#4.1 - 名前 - 肩書の形式を含めてください。", editor: "編集可能なメールテンプレート", bold: "太字", italic: "斜体", underline: "下線", yellow: "黄色マーカー", red: "赤字", fontColor: "文字色", highlightColor: "マーカー色", remove: "書式を解除", undo: "元に戻す", redo: "やり直す", select: "全選択", choose: "先にメール内の文字を選択してください。", links: "Book Nowリンク", missing: "件のリンクが未設定", linkHelp: "原文に含まれる実際のリンクだけを使用します。追加・変更しても、編集済みの文字色やマーカーは保持します。", angles: "Angle", experts: "名", edited: "作り直すと、現在の編集内容が置き換わります。", dark: "テーマを切替", ready: "作成しました",
  },
  zh: { ...en,
    mode: "邮件内容", introMode: "专家介绍", availabilityMode: "姓名＋Availability", nameOnly: "仅姓名（省略职位与任职日期）",
    availabilityHelp: "粘贴完整资料，或只粘贴专家标题及Availability部分。可用时间会按专家分别整理。", availabilityPasteHelp: "保留原文的日期与时间，不进行时差换算。", availabilityOutputHelp: "每位专家的标题与可用时间分别放在独立框中。可直接编辑和修改文字格式。",
    unavailable: "尚未提供可用时间。", settingsChanged: "输出设置已更改，请重新生成以应用到下方邮件。",
    selectIntroductions: "全选所有介绍", copyIntroductions: "只复制介绍", selectedIntroductions: "已选中所有介绍。格式仅应用于介绍，Ctrl+C / ⌘C 可一次复制全部介绍。", cancelSelection: "取消选择", noIntroductions: "没有可选择的介绍内容。",
    subtitle: "专家介绍或可用时间，生成后可直接粘贴到邮件。", privacy: "所有资料仅在当前浏览器内处理。",
    source: "1. 粘贴专家资料", sourceHelp: "粘贴带 Angle 标题的 4.1.0 内容。保留原文的职位、任职日期和介绍。", input: "4.1.0 专家资料", pasteHelp: "从原网页复制粘贴时，会保留 Book Now 链接。纯文字中缺少的链接可在下方补充。",
    generate: "生成邮件模板", regenerate: "重新生成模板", clear: "清空", output: "2. 编辑并复制", outputHelp: "选中邮件正文中的文字，即可加黄色荧光、改红色字体，或直接修改内容。", copy: "复制邮件（保留格式）", plain: "复制纯文字", copied: "已复制，直接用 Ctrl+V / ⌘V 粘贴到邮件即可。", copyError: "暂时无法复制。请在编辑区全选，再使用 Ctrl+C / ⌘C。",
    empty: "生成的邮件模板会显示在这里。", error: "没有识别到专家，请包含 #4.1 - 姓名 - 标题 这样的行。", editor: "可编辑的邮件模板", bold: "加粗", italic: "斜体", underline: "下划线", yellow: "黄色荧光", red: "红色字体", fontColor: "字体颜色", highlightColor: "荧光颜色", remove: "清除格式", undo: "撤销", redo: "重做", select: "全选正文", choose: "请先在邮件正文中选中文字。", links: "Book Now 预约链接", missing: "个链接未添加", linkHelp: "只使用原文中实际存在的链接。可以给专家补充或修改预约链接，已编辑的颜色和荧光会保留。", angles: "个 angle", experts: "位专家", edited: "重新生成会替换当前的编辑内容。", dark: "切换主题", ready: "模板已生成",
  },
};

export function EmailTemplatePanel({ theme, language, navigation, onToggleTheme, onLanguageChange }: {
  theme: "light" | "dark"; language: Language; navigation: ReactNode;
  onToggleTheme: () => void; onLanguageChange: (value: Language) => void;
}) {
  const t = translations[language === "ja" ? "ja" : language === "zh_cn" || language === "zh_tw" ? "zh" : "en"];
  const [raw, setRaw] = useState("");
  const [angles, setAngles] = useState<EmailAngle[]>([]);
  const [mode, setMode] = useState<EmailTemplateMode>("introduction");
  const [nameOnly, setNameOnly] = useState(false);
  const [appliedOptions, setAppliedOptions] = useState({ mode: "introduction" as EmailTemplateMode, nameOnly: false });
  const [notice, setNotice] = useState("");
  const [error, setError] = useState(false);
  const [dirty, setDirty] = useState(false);
  const [fontColor, setFontColor] = useState("#dc2626");
  const [highlightColor, setHighlightColor] = useState("#fff176");
  const [introductionsSelected, setIntroductionsSelected] = useState(false);
  const introductionSelection = useRef(false);
  const editor = useRef<HTMLDivElement>(null);
  const savedRange = useRef<Range | null>(null);
  const experts = angles.flatMap((angle) => angle.experts);
  const missing = experts.filter((expert) => !safeEmailUrl(expert.bookingUrl)).length;
  const availabilityOutput = appliedOptions.mode === "availability";
  const settingsPending = !!experts.length && (mode !== appliedOptions.mode || (mode === "availability" && nameOnly !== appliedOptions.nameOnly));

  function setIntroductionSelection(value: boolean) {
    introductionSelection.current = value; setIntroductionsSelected(value);
  }

  function rememberSelection() {
    const selection = window.getSelection();
    if (selection?.rangeCount && editor.current?.contains(selection.getRangeAt(0).commonAncestorContainer)) savedRange.current = selection.getRangeAt(0).cloneRange();
  }
  useEffect(() => {
    document.addEventListener("selectionchange", rememberSelection);
    return () => document.removeEventListener("selectionchange", rememberSelection);
  }, []);

  function generate() {
    const parsed = parseEmailTemplate(raw);
    if (!parsed.length) { setNotice(t.error); setError(true); return; }
    if (editor.current) editor.current.innerHTML = buildEmailTemplate(parsed, { mode, nameOnly, missingAvailability: t.unavailable });
    setAppliedOptions({ mode, nameOnly });
    setIntroductionSelection(false);
    setAngles(parsed); setDirty(false); savedRange.current = null;
    setNotice(`${t.ready} · ${parsed.length} ${t.angles} · ${parsed.flatMap((angle) => angle.experts).length} ${t.experts}`); setError(false);
    document.getElementById("email-results")?.scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function clear() {
    setRaw(""); setAngles([]); setNotice(""); setDirty(false); savedRange.current = null;
    setIntroductionSelection(false);
    if (editor.current) editor.current.innerHTML = "";
  }
  function pasteProfiles(event: ClipboardEvent<HTMLTextAreaElement>) {
    const html = event.clipboardData.getData("text/html");
    if (!html) return;
    const plain = event.clipboardData.getData("text/plain");
    const document = new DOMParser().parseFromString(html, "text/html");
    const chosen = chooseEmailClipboardText(plain, emailClipboardNodeToText(document.body));
    if (chosen === plain) return;
    event.preventDefault();
    const { selectionStart: start, selectionEnd: end } = event.currentTarget;
    setRaw((value) => value.slice(0, start) + chosen + value.slice(end));
  }
  function restoreSelection() {
    const range = savedRange.current;
    if (!range || !editor.current?.contains(range.commonAncestorContainer)) { setNotice(t.choose); setError(false); return false; }
    editor.current.focus();
    const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(range);
    return true;
  }
  function format(command: string, value?: string) {
    if (introductionSelection.current && editor.current) {
      if (command === "undo" || command === "redo") {
        editor.current.focus({ preventScroll: true }); document.execCommand(command);
        window.getSelection()?.removeAllRanges();
      } else formatEmailIntroductions(editor.current, command, value);
      savedRange.current = null; setDirty(true); setNotice(""); return;
    }
    if (!restoreSelection()) return;
    document.execCommand("styleWithCSS", false, "true");
    document.execCommand(command, false, value);
    rememberSelection(); setDirty(true); setNotice("");
  }
  function selectAll() {
    if (!editor.current) return;
    setIntroductionSelection(false);
    editor.current.focus();
    const range = document.createRange(); range.selectNodeContents(editor.current);
    const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(range); savedRange.current = range.cloneRange();
  }
  function selectIntroductions() {
    if (!editor.current || !emailIntroductionElements(editor.current).length) { setNotice(t.noIntroductions); setError(false); return; }
    editor.current.focus({ preventScroll: true }); window.getSelection()?.removeAllRanges();
    savedRange.current = null; setIntroductionSelection(true); setNotice("");
  }
  function copySelectedIntroductions(event: ClipboardEvent<HTMLDivElement>) {
    if (!introductionSelection.current || !editor.current) return;
    const html = sanitizeEmailHtml(emailIntroductionsHtml(editor.current));
    event.preventDefault(); event.clipboardData.setData("text/html", html); event.clipboardData.setData("text/plain", emailHtmlToPlainText(html));
  }
  async function copy(plainOnly = false, introductionsOnly = false) {
    try {
      const ok = editor.current && await copyEmailContent(editor.current, plainOnly, introductionsOnly);
      setNotice(ok ? t.copied : t.copyError); setError(!ok);
    } catch { setNotice(t.copyError); setError(true); }
  }
  function changeLink(key: string, value: string) {
    setAngles((current) => current.map((angle) => ({ ...angle, experts: angle.experts.map((expert) => expert.key === key ? { ...expert, bookingUrl: value } : expert) })));
    if (editor.current) updateEmailBookingLink(editor.current, key, value);
    setDirty(true); setNotice("");
  }
  function pasteEditor(event: ClipboardEvent<HTMLDivElement>) {
    event.preventDefault();
    setIntroductionSelection(false);
    const html = event.clipboardData.getData("text/html");
    if (html) document.execCommand("insertHTML", false, sanitizeEmailHtml(html));
    else document.execCommand("insertText", false, event.clipboardData.getData("text/plain"));
    setDirty(true); rememberSelection();
  }
  const button = (label: string, symbol: ReactNode, command: string, value?: string, className = "") =>
    <button className={className} type="button" title={label} aria-label={label} onMouseDown={(event) => event.preventDefault()} onClick={() => format(command, value)}>{symbol}</button>;

  return <main className="app-shell email-template-shell"><div className="container">
    <header className="topbar"><div><div className="eyebrow">TAYA TOOL</div><h1>{t.title}</h1><p className="subtitle">{t.subtitle}</p></div><div className="controls">
      <label className="sr-only" htmlFor="email-language">Language</label><select id="email-language" value={language} onChange={(event) => onLanguageChange(event.target.value as Language)}><option value="en">English</option><option value="ja">日本語</option><option value="zh_cn">中文（简体）</option><option value="zh_tw">中文（繁體）</option><option value="mn">Монгол</option></select>
      <button type="button" className="theme-toggle" onClick={onToggleTheme} aria-label={t.dark}>{theme === "light" ? "🌙" : "☀️"}</button>
    </div></header>
    {navigation}<div className="privacy-note"><span aria-hidden="true">🔒</span>{t.privacy}</div>
    <section className="card"><div className="section-heading"><div><h2>{t.source}</h2><p>{mode === "availability" ? t.availabilityHelp : t.sourceHelp}</p></div></div>
      <div className="email-mode-config"><span className="field-label" id="email-mode-label">{t.mode}</span><div className="email-mode-options" role="group" aria-labelledby="email-mode-label">
        <button type="button" aria-pressed={mode === "introduction"} onClick={() => setMode("introduction")}>{t.introMode}</button><button type="button" aria-pressed={mode === "availability"} onClick={() => setMode("availability")}>{t.availabilityMode}</button>
      </div>{mode === "availability" && <label className="email-name-only"><input type="checkbox" checked={nameOnly} onChange={(event) => setNameOnly(event.target.checked)} />{t.nameOnly}</label>}</div>
      <label className="field-label" htmlFor="email-raw-profiles">{t.input}</label><textarea id="email-raw-profiles" className="raw-input email-source" placeholder={mode === "availability" ? t.availabilityPlaceholder : t.placeholder} value={raw} onChange={(event) => setRaw(event.target.value)} onPaste={pasteProfiles} spellCheck={false} />
      <p className="email-help">{mode === "availability" ? t.availabilityPasteHelp : t.pasteHelp}</p><div className="email-source-actions"><button type="button" className="button button-primary" onClick={generate} disabled={!raw.trim()}>{angles.length ? t.regenerate : t.generate}</button><button type="button" className="button button-muted" onClick={clear}>{t.clear}</button>{dirty && <small>{t.edited}</small>}</div>
    </section>
    <section className="card email-results" id="email-results"><div className="section-heading"><div><h2>{t.output}</h2><p>{availabilityOutput ? t.availabilityOutputHelp : t.outputHelp}</p></div><div className="email-copy-actions"><button type="button" className="button button-primary" disabled={!experts.length || settingsPending} onClick={() => copy()}>{t.copy}</button><button type="button" className="button button-muted" disabled={!experts.length || settingsPending} onClick={() => copy(true)}>{t.plain}</button></div></div>
      {settingsPending && <div className="email-settings-pending" role="status"><span>{t.settingsChanged}</span><button type="button" className="button button-primary" onClick={generate} disabled={!raw.trim()}>{t.regenerate}</button></div>}
      {notice && <p className={`email-notice ${error ? "is-error" : ""}`} role="status">{notice}</p>}
      {!experts.length && <div className="empty-state">{t.empty}</div>}
      <div hidden={!experts.length}>
        <div className="email-toolbar" role="toolbar" aria-label={t.output}>
          {button(t.bold, <strong>B</strong>, "bold")}{button(t.italic, <em>I</em>, "italic")}{button(t.underline, <u>U</u>, "underline")}
          <span className="email-toolbar-divider" />{button(t.yellow, <span className="email-yellow-sample">ab</span>, "hiliteColor", "#fff176", "email-format-yellow")}{button(t.red, <span className="email-red-sample">A</span>, "foreColor", "#dc2626", "email-format-red")}
          <label className="email-color-picker" title={t.fontColor}><span>{t.fontColor}</span><input type="color" aria-label={t.fontColor} value={fontColor} onChange={(event) => { setFontColor(event.target.value); format("foreColor", event.target.value); }} /></label>
          <label className="email-color-picker" title={t.highlightColor}><span>{t.highlightColor}</span><input type="color" aria-label={t.highlightColor} value={highlightColor} onChange={(event) => { setHighlightColor(event.target.value); format("hiliteColor", event.target.value); }} /></label>
          <span className="email-toolbar-divider" />{button(t.remove, "Tx", "removeFormat")}{button(t.undo, "↶", "undo")}{button(t.redo, "↷", "redo")}<button type="button" onMouseDown={(event) => event.preventDefault()} onClick={selectAll}>{t.select}</button>
          {!availabilityOutput && <><button type="button" className="email-select-introductions" disabled={settingsPending} aria-pressed={introductionsSelected} onMouseDown={(event) => event.preventDefault()} onClick={selectIntroductions}>{t.selectIntroductions}</button>
          <button type="button" disabled={settingsPending} onMouseDown={(event) => event.preventDefault()} onClick={() => copy(false, true)}>{t.copyIntroductions}</button></>}
        </div>
        {introductionsSelected && <div className="email-introduction-selection" role="status"><span>{t.selectedIntroductions}</span><button type="button" onClick={() => setIntroductionSelection(false)}>{t.cancelSelection}</button></div>}
        <div className="email-paper"><div ref={editor} className={`email-editor${introductionsSelected ? " is-introductions-selected" : ""}`} role="textbox" aria-label={t.editor} aria-multiline="true" contentEditable suppressContentEditableWarning spellCheck={false}
          onInput={() => { setDirty(true); setNotice(""); rememberSelection(); }} onMouseDown={() => setIntroductionSelection(false)} onMouseUp={rememberSelection} onKeyUp={rememberSelection} onPaste={pasteEditor} onCopy={copySelectedIntroductions}
          onKeyDown={(event) => {
            if (!introductionSelection.current) return;
            if (["Control", "Meta", "Shift", "Alt"].includes(event.key)) return;
            if (event.key === "Escape") { setIntroductionSelection(false); return; }
            if (event.ctrlKey || event.metaKey) {
              const command = { b: "bold", i: "italic", u: "underline", z: event.shiftKey ? "redo" : "undo", y: "redo" }[event.key.toLowerCase()];
              if (command) { event.preventDefault(); format(command); return; }
              if (event.key.toLowerCase() === "c") { event.preventDefault(); void copy(false, true); return; }
            }
            setIntroductionSelection(false);
          }} /></div>
        {!availabilityOutput && <details className="email-booking-links"><summary>{t.links} <span>{missing ? `${missing} ${t.missing}` : `✓ ${experts.length}`}</span></summary><p>{t.linkHelp}</p><div className="email-links-grid">{experts.map((expert) => <label key={expert.key}><span>{expert.number} · {expert.name}</span><input type="url" placeholder="https://scheduler.thirdbridge.com/…" value={expert.bookingUrl} onChange={(event) => changeLink(expert.key, event.target.value)} /></label>)}</div></details>}
      </div>
    </section><footer>Taya Tool · Email Template</footer>
  </div></main>;
}
