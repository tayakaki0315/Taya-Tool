"use client";

import { useEffect, useRef, useState } from "react";
import { allocateSheetName, memberSheets, RESERVED_SHEET_NAMES, sheetsAreConfirmed } from "../../lib/sheet-groups";

type Member = { id: string; number: string; name: string; company: string; sheetName: string; sheetNames?: string[] };
const copy = {
  en: {
    title: "Sheets & experts", help: "Full angle names are preserved. Excel tabs use shorter names when needed; the full name stays in the sheet. Confirm every angle name before exporting.",
    edit: "Choose experts", rename: "Sheet name", finalName: "Excel sheet name", confirmed: "Name confirmed", confirm: "Confirm name", pending: "Confirm all sheet names to export.", ready: "All sheet names confirmed", add: "Add sheet", newName: "New sheet name", empty: "Click to choose experts", remove: "Delete empty sheet", cancel: "Cancel", save: "Apply selection", search: "Search name, number or company…", move: "Move", moveHelp: "Newly selected experts leave their previous sheets.", duplicate: "Copy", copyHelp: "Keep the experts in their original sheets too.", current: "Current sheet", none: "No matching experts", chosen: "selected", names: "All experts in one sheet", separate: "One sheet per expert", close: "Close", selectAll: "Select visible", unselect: "Clear visible",
  },
  ja: {
    title: "Sheet・エキスパート管理", help: "Angle名は全文を保持します。Excelのタブ名は必要に応じて短縮し、表内には全文を残します。出力前にすべての名前を確認してください。",
    edit: "エキスパートを選択", rename: "Sheet名", finalName: "ExcelのSheet名", confirmed: "名前確認済み", confirm: "名前を確認", pending: "すべてのSheet名を確認すると出力できます。", ready: "すべてのSheet名を確認済み", add: "Sheetを追加", newName: "新しいSheet名", empty: "クリックしてエキスパートを選択", remove: "空のSheetを削除", cancel: "キャンセル", save: "選択を適用", search: "名前・番号・企業で検索…", move: "移動", moveHelp: "新しく選択したエキスパートは元のSheetから移動します。", duplicate: "コピー", copyHelp: "元のSheetにもエキスパートを残します。", current: "所属Sheet", none: "該当するエキスパートはいません", chosen: "名を選択", names: "全員を1つのSheetに", separate: "1名につき1つのSheet", close: "閉じる", selectAll: "表示中を選択", unselect: "表示中を解除",
  },
  zh: {
    title: "Sheet 与专家管理", help: "完整保留 Angle 名称。Excel 标签名过长时会缩短，表内仍保留全名。导出前，请确认每个名称。",
    edit: "选择专家", rename: "Sheet 名称", finalName: "Excel 中的名称", confirmed: "名称已确认", confirm: "确认名称", pending: "确认所有 Sheet 名称后即可导出。", ready: "所有 Sheet 名称已确认", add: "添加 Sheet", newName: "新的 Sheet 名称", empty: "点击选择专家", remove: "删除空 Sheet", cancel: "取消", save: "确认选择", search: "搜索姓名、编号或公司……", move: "移动", moveHelp: "新选入的专家会从原来的 Sheet 消失。", duplicate: "复制", copyHelp: "同时保留在原来的 Sheet 中。", current: "目前所属", none: "没有匹配的专家", chosen: "位已选择", names: "全部放到一个 Sheet", separate: "每位专家单独一个 Sheet", close: "关闭", selectAll: "选中搜索结果", unselect: "取消搜索结果",
  },
};
type Text = typeof copy.en;

function SheetCard({ name, names, members, confirmed, text, onRename, onInvalidate, onOpen, onDelete }: {
  name: string; names: string[]; members: Member[]; confirmed: boolean; text: Text;
  onRename: (name: string, requested: string, confirmed: boolean) => void;
  onInvalidate: (name: string) => void; onOpen: () => void; onDelete: () => void;
}) {
  const [draft, setDraft] = useState(name);
  const nameInput = useRef<HTMLTextAreaElement>(null);
  useEffect(() => setDraft(name), [name]);
  useEffect(() => {
    const resize = () => { const input = nameInput.current; if (input) { input.style.height = "0px"; input.style.height = `${input.scrollHeight + input.offsetHeight - input.clientHeight}px`; } };
    resize();
    window.addEventListener("resize", resize);
    return () => window.removeEventListener("resize", resize);
  }, [draft]);
  const used = new Set(RESERVED_SHEET_NAMES.map((item) => item.toLowerCase()));
  const finalName = names.map((item) => allocateSheetName(item === name ? draft : item, used))[names.indexOf(name)];
  return <article className={`pro-sheet-card ${confirmed ? "is-confirmed" : ""}`}>
    <div className="pro-sheet-name-row"><label><span>{text.rename}</span><textarea ref={nameInput} rows={2} wrap="soft" value={draft} onChange={(event) => { setDraft(event.target.value); onInvalidate(name); }} onBlur={() => { if (draft.trim() && draft !== name) onRename(name, draft, false); }} /></label><span className="pro-sheet-count">{members.length}</span></div>
    {draft !== finalName && <small className="pro-sheet-normalized">{text.finalName}: <strong>{finalName}</strong></small>}
    <label className="pro-sheet-confirm"><input type="checkbox" checked={confirmed} disabled={!draft.trim()} onChange={(event) => onRename(name, draft, event.target.checked)} /><span>{confirmed ? text.confirmed : text.confirm}</span></label>
    <button className="pro-sheet-open" type="button" onClick={onOpen} aria-label={`${text.edit}: ${name}`}>
      {members.length ? <ul>{members.map((member) => <li key={member.id}><span>{member.number}</span><strong>{member.name}</strong><small>{member.company}</small></li>)}</ul> : <span className="pro-sheet-empty">＋ {text.empty}</span>}
      <span className="pro-sheet-open-label">{text.edit} <span aria-hidden="true">↗</span></span>
    </button>
    {!members.length && names.length > 1 && <button className="text-danger" type="button" onClick={onDelete}>{text.remove}</button>}
  </article>;
}

function ExpertPicker({ name, records, text, onClose, onApply }: {
  name: string; records: Member[]; text: Text; onClose: () => void;
  onApply: (name: string, selected: string[], mode: "move" | "copy") => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [query, setQuery] = useState("");
  const [mode, setMode] = useState<"move" | "copy">("move");
  const [selected, setSelected] = useState(() => records.filter((record) => memberSheets(record).includes(name)).map((record) => record.id));
  useEffect(() => { const element = dialog.current; element?.showModal(); return () => element?.close(); }, []);
  const visible = records.filter((record) => `${record.number} ${record.name} ${record.company}`.toLowerCase().includes(query.trim().toLowerCase()));
  function toggle(id: string) { setSelected((current) => current.includes(id) ? current.filter((item) => item !== id) : [...current, id]); }
  return <dialog ref={dialog} className="pro-expert-dialog" aria-labelledby="pro-picker-title" onCancel={onClose} onClick={(event) => { if (event.target === event.currentTarget) { const bounds = event.currentTarget.getBoundingClientRect(); if (event.clientX < bounds.left || event.clientX > bounds.right || event.clientY < bounds.top || event.clientY > bounds.bottom) onClose(); } }}>
    <header className="pro-picker-header"><div><span className="eyebrow">EXCEL PRO</span><h2 id="pro-picker-title">{name}</h2><p>{text.edit} · {records.length}</p></div><button type="button" className="modal-close" onClick={onClose} aria-label={text.close}>×</button></header>
    <div className="pro-picker-controls"><input autoFocus type="search" placeholder={text.search} aria-label={text.search} value={query} onChange={(event) => setQuery(event.target.value)} />
      <fieldset className="pro-picker-mode"><legend className="sr-only">{text.move} / {text.duplicate}</legend>{(["move", "copy"] as const).map((value) => <label key={value} className={mode === value ? "is-selected" : ""}><input type="radio" name="expert-transfer-mode" checked={mode === value} onChange={() => setMode(value)} /><span><strong>{value === "move" ? text.move : text.duplicate}</strong><small>{value === "move" ? text.moveHelp : text.copyHelp}</small></span></label>)}</fieldset>
      <div className="pro-picker-bulk"><span>{selected.length} {text.chosen}</span><button type="button" onClick={() => setSelected((current) => [...new Set([...current, ...visible.map((record) => record.id)])])}>{text.selectAll}</button><button type="button" onClick={() => setSelected((current) => current.filter((id) => !visible.some((record) => record.id === id)))}>{text.unselect}</button></div>
    </div>
    <div className="pro-picker-list">{visible.length ? visible.map((record) => <label key={record.id} className={`pro-picker-expert ${selected.includes(record.id) ? "is-selected" : ""}`}><input type="checkbox" checked={selected.includes(record.id)} onChange={() => toggle(record.id)} /><span className="pro-picker-expert-body"><strong><span>{record.number}</span> {record.name}</strong><span>{record.company}</span><small>{text.current}: {memberSheets(record).join(" · ")}</small></span></label>) : <p>{text.none}</p>}</div>
    <footer className="pro-picker-footer"><button type="button" className="button button-muted" onClick={onClose}>{text.cancel}</button><button type="button" className="button button-primary" onClick={() => onApply(name, selected, mode)}>{text.save}</button></footer>
  </dialog>;
}

export function ProSheetOrganizer({ records, names, confirmed, language, onRename, onInvalidate, onAdd, onDelete, onSelection, onLayout }: {
  records: Member[]; names: string[]; confirmed: string[]; language: "en" | "ja" | "zh";
  onRename: (name: string, requested: string, confirm: boolean) => void; onInvalidate: (name: string) => void;
  onAdd: (name: string) => void; onDelete: (name: string) => void;
  onSelection: (name: string, selected: string[], mode: "move" | "copy") => void;
  onLayout: (layout: "single" | "perExpert") => void;
}) {
  const text = copy[language];
  const [newName, setNewName] = useState("");
  const [opened, setOpened] = useState<string | null>(null);
  return <section className="pro-sheet-organizer" aria-labelledby="pro-sheet-organizer-title">
    <div className="pro-organizer-heading"><div><span className="eyebrow">EXCEL PRO</span><h3 id="pro-sheet-organizer-title">{text.title}</h3><p>{text.help}</p></div><div className="pro-sheet-add"><input placeholder={text.newName} aria-label={text.newName} value={newName} onChange={(event) => setNewName(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter" && newName.trim()) { onAdd(newName); setNewName(""); } }} /><button type="button" className="button button-secondary" disabled={!newName.trim()} onClick={() => { onAdd(newName); setNewName(""); }}>＋ {text.add}</button></div></div>
    <div className="pro-sheet-layout"><button type="button" onClick={() => onLayout("single")}>{text.names}</button><button type="button" onClick={() => onLayout("perExpert")}>{text.separate}</button></div>
    <div className="pro-sheet-grid">{names.map((name, index) => <SheetCard key={index} name={name} names={names} members={records.filter((record) => memberSheets(record).includes(name))} confirmed={confirmed.includes(name)} text={text} onRename={onRename} onInvalidate={onInvalidate} onOpen={() => setOpened(name)} onDelete={() => onDelete(name)} />)}</div>
    <p className={`pro-sheet-status ${sheetsAreConfirmed(names, confirmed) ? "is-ready" : ""}`} role="status">{sheetsAreConfirmed(names, confirmed) ? `✓ ${text.ready}` : text.pending}</p>
    {opened && <ExpertPicker key={opened} name={opened} records={records} text={text} onClose={() => setOpened(null)} onApply={(name, selected, mode) => { onSelection(name, selected, mode); setOpened(null); }} />}
  </section>;
}
