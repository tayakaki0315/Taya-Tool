import { cleanText } from "./expert-parser.ts";
import { escapeEmailHtml, safeEmailUrl } from "./email-template.ts";

const TAGS = new Set(["P", "DIV", "BR", "STRONG", "B", "EM", "I", "U", "S", "SPAN", "MARK", "A", "TABLE", "TBODY", "TR", "TD", "TH", "UL", "OL", "LI", "BLOCKQUOTE", "H1", "H2", "H3", "H4", "HR"]);
const DROP = new Set(["SCRIPT", "STYLE", "IFRAME", "OBJECT", "EMBED", "IMG", "SVG", "MATH", "INPUT", "BUTTON", "TEXTAREA", "SELECT", "NOSCRIPT"]);
const STYLES = ["color", "background-color", "font-family", "font-size", "font-weight", "font-style", "text-decoration", "text-align", "line-height", "vertical-align", "padding", "padding-top", "padding-right", "padding-bottom", "padding-left", "margin", "margin-top", "margin-right", "margin-bottom", "margin-left", "border", "border-collapse", "border-spacing", "width", "max-width", "white-space", "overflow-wrap", "word-break", "list-style-type", "list-style-position"];

// Copy only email-compatible structure and inline text formatting. Never carry
// scripts, event attributes, external images or unsafe link protocols from paste.
export function sanitizeEmailHtml(html: string) {
  const document = new DOMParser().parseFromString(html, "text/html");
  function serialize(node: Node): string {
    if (node.nodeType === 3) return escapeEmailHtml(node.textContent || "");
    if (node.nodeType !== 1) return "";
    const element = node as HTMLElement;
    let tag = element.tagName;
    if (DROP.has(tag)) return "";
    const children = [...element.childNodes].map(serialize).join("");
    if (tag === "TD" && element.hasAttribute("data-email-book") && !element.textContent?.trim()) return "";
    if (tag === "FONT") {
      tag = "SPAN";
      const color = element.getAttribute("color");
      if (color) element.style.color = color;
    }
    if (!TAGS.has(tag)) return children;
    let attributes = "";
    if (tag === "A") {
      const href = safeEmailUrl(element.getAttribute("href") || "");
      if (!href) return children;
      attributes += ` href="${escapeEmailHtml(href)}"`;
    }
    if (tag === "TABLE") attributes += ' role="presentation" cellpadding="0" cellspacing="0"';
    const style = STYLES.flatMap((property) => {
      const value = element.style.getPropertyValue(property).trim();
      return value && !/[<>]|url\s*\(|expression\s*\(|javascript:|@/i.test(value) ? [`${property}:${value}`] : [];
    }).join(";");
    if (style) attributes += ` style="${escapeEmailHtml(style)}"`;
    return tag === "BR" || tag === "HR" ? `<${tag.toLowerCase()}${attributes}>` : `<${tag.toLowerCase()}${attributes}>${children}</${tag.toLowerCase()}>`;
  }
  return [...document.body.childNodes].map(serialize).join("");
}

export function emailHtmlToPlainText(html: string) {
  const document = new DOMParser().parseFromString(html, "text/html");
  function text(node: Node): string {
    if (node.nodeType === 3) return node.textContent || "";
    if (node.nodeType !== 1) return "";
    const element = node as HTMLElement;
    if (DROP.has(element.tagName)) return "";
    if (element.tagName === "BR") return "\n";
    const children = [...node.childNodes].map(text).join("");
    if (element.tagName === "A") {
      const url = safeEmailUrl(element.getAttribute("href") || "");
      return url && children !== url ? `${children} (${url})` : children;
    }
    return ["P", "DIV", "TR", "TD", "TH", "LI", "H1", "H2", "H3", "H4"].includes(element.tagName) ? `\n${children}\n` : children;
  }
  return cleanText(text(document.body));
}

export function updateEmailBookingLink(editor: HTMLElement, key: string, value: string) {
  const cell = [...editor.querySelectorAll<HTMLElement>("[data-email-book]")].find((element) => element.dataset.emailBook === key);
  if (!cell) return;
  const url = safeEmailUrl(value);
  cell.replaceChildren();
  cell.style.cssText = "";
  if (url) {
    const link = document.createElement("a");
    link.href = url;
    link.textContent = "Book Now";
    link.style.cssText = "color:#3d85a8;text-decoration:underline;";
    cell.append(document.createTextNode(" "), link);
  }
}

export function emailIntroductionElements(editor: HTMLElement) {
  return [...editor.querySelectorAll<HTMLElement>("[data-email-intro]")].filter((element) => element.textContent?.trim());
}

export function emailIntroductionsHtml(editor: HTMLElement) {
  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.55;color:#000000;">${emailIntroductionElements(editor).map((element) => element.outerHTML).join("")}</div>`;
}

// Build the batch change off-screen, then insert it as one native edit so Undo
// restores every introduction together. Headers and booking links stay intact.
export function formatEmailIntroductions(editor: HTMLElement, command: string, value?: string) {
  const originals = emailIntroductionElements(editor);
  if (!originals.length) return false;
  const clone = editor.cloneNode(true) as HTMLElement;
  const targets = emailIntroductionElements(clone);
  const textNodes = (element: HTMLElement) => {
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];
    while (walker.nextNode()) if (walker.currentNode.textContent?.trim()) nodes.push(walker.currentNode as Text);
    return nodes;
  };
  const properties: Record<string, string> = { bold: "font-weight", italic: "font-style", underline: "text-decoration", foreColor: "color", hiliteColor: "background-color" };
  const property = properties[command];
  if (!property && command !== "removeFormat") return false;
  let nextValue = value || "";
  if (["bold", "italic", "underline"].includes(command)) {
    const allActive = originals.flatMap(textNodes).every((node) => {
      const style = getComputedStyle(node.parentElement!);
      if (command === "bold") return style.fontWeight === "bold" || Number(style.fontWeight) >= 600;
      if (command === "italic") return style.fontStyle === "italic";
      let parent = node.parentElement;
      while (parent && editor.contains(parent)) {
        if (getComputedStyle(parent).textDecorationLine.includes("underline")) return true;
        parent = parent.parentElement;
      }
      return false;
    });
    nextValue = command === "bold" ? allActive ? "normal" : "bold" : command === "italic" ? allActive ? "normal" : "italic" : allActive ? "none" : "underline";
  }
  for (const target of targets) {
    if (command === "removeFormat") {
      for (const element of [target, ...target.querySelectorAll<HTMLElement>("*")]) {
        for (const key of ["color", "background-color", "font-weight", "font-style", "text-decoration", "font-size", "font-family"]) element.style.removeProperty(key);
        if (["B", "STRONG", "I", "EM", "U", "S", "MARK", "FONT"].includes(element.tagName)) element.replaceWith(...element.childNodes);
      }
    } else {
      // Clear nested decorations first so toggling underline off also removes
      // a previously inherited underline, while preserving all source text.
      if (command === "underline") {
        for (const element of [target, ...target.querySelectorAll<HTMLElement>("*")]) {
          element.style.removeProperty("text-decoration");
          if (element.tagName === "U") element.replaceWith(...element.childNodes);
        }
      }
      for (const node of textNodes(target)) {
        const span = document.createElement("span");
        span.style.setProperty(property, nextValue);
        node.replaceWith(span); span.appendChild(node);
      }
    }
  }
  editor.focus({ preventScroll: true });
  const selection = window.getSelection();
  const range = document.createRange(); range.selectNodeContents(editor);
  selection?.removeAllRanges(); selection?.addRange(range);
  const changed = document.execCommand("insertHTML", false, clone.innerHTML);
  selection?.removeAllRanges();
  return changed;
}

export async function copyEmailContent(editor: HTMLElement, plainOnly = false, introductionsOnly = false) {
  const html = sanitizeEmailHtml(introductionsOnly ? emailIntroductionsHtml(editor) : editor.innerHTML);
  const plain = emailHtmlToPlainText(html);
  if (!plain) return false;
  try {
    if (!plainOnly && navigator.clipboard?.write && typeof ClipboardItem !== "undefined") {
      await navigator.clipboard.write([new ClipboardItem({
        "text/html": new Blob([html], { type: "text/html" }),
        "text/plain": new Blob([plain], { type: "text/plain" }),
      })]);
      return true;
    }
    if (plainOnly && navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(plain);
      return true;
    }
  } catch { /* Use the browser's copy event when clipboard permissions differ. */ }
  const selection = window.getSelection();
  const previous = selection?.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
  editor.focus();
  const range = document.createRange();
  range.selectNodeContents(editor);
  selection?.removeAllRanges();
  selection?.addRange(range);
  let copied = false;
  const handle = (event: ClipboardEvent) => {
    if (!event.clipboardData) return;
    event.clipboardData.setData("text/plain", plain);
    if (!plainOnly) event.clipboardData.setData("text/html", html);
    event.preventDefault();
    copied = true;
  };
  document.addEventListener("copy", handle);
  try { return document.execCommand("copy") && copied; }
  finally {
    document.removeEventListener("copy", handle);
    if (previous && editor.contains(previous.commonAncestorContainer)) {
      selection?.removeAllRanges(); selection?.addRange(previous);
    }
  }
}
