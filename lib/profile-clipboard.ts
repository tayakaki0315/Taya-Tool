import { EXPERT_HEADER_SOURCE, cleanText } from "./expert-parser.ts";
import { splitGroupedExpertInput } from "./sheet-groups.ts";

type ClipboardNode = {
  nodeType: number;
  nodeName: string;
  textContent: string | null;
  childNodes: Iterable<ClipboardNode>;
};

const BLOCK_ELEMENTS = new Set(["P", "DIV", "TABLE", "THEAD", "TBODY", "TR", "TD", "TH", "LI", "UL", "OL", "H1", "H2", "H3", "H4", "H5", "H6", "SECTION", "ARTICLE"]);

export function clipboardNodeToText(node: ClipboardNode): string {
  if (node.nodeType === 3) return node.textContent || "";
  const tag = node.nodeName.toUpperCase();
  if (["SCRIPT", "STYLE", "NOSCRIPT", "HEAD"].includes(tag)) return "";
  if (tag === "BR") return "\n";
  const content = [...node.childNodes].map(clipboardNodeToText).join("");
  return BLOCK_ELEMENTS.has(tag) ? `\n${content}\n` : content;
}

function profileKeys(text: string) {
  return [...text.matchAll(new RegExp(EXPERT_HEADER_SOURCE, "gm"))].map((match) => `${match[1]}::${cleanText(match[2]).toLowerCase()}`);
}

export function chooseProfileClipboardText(plain: string, formatted: string) {
  const rich = cleanText(formatted);
  const richKeys = profileKeys(rich);
  const plainKeys = profileKeys(cleanText(plain));
  const available = new Map<string, number>();
  for (const key of richKeys) available.set(key, (available.get(key) || 0) + 1);
  const preservesExperts = plainKeys.every((key) => {
    const count = available.get(key) || 0;
    if (!count) return false;
    available.set(key, count - 1);
    return true;
  });
  const namedGroups = (text: string) => splitGroupedExpertInput(text).filter((group) => !group.untitled).length;
  // Prefer rich clipboard content only when it recovers titles and retains every expert.
  return richKeys.length && preservesExperts && namedGroups(rich) > namedGroups(plain) ? rich : plain;
}
