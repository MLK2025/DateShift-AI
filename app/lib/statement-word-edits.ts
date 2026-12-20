import { applyIndexedWordChanges, type DocumentChange } from "./document-export";
import type { indexWordText } from "./word-text";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
type MetadataChange = DocumentChange & { metadata?: boolean; collapse?: boolean };

export function applyStatementWordChanges(indexed: ReturnType<typeof indexWordText>, changes: MetadataChange[]) {
  if (applyIndexedWordChanges(indexed, changes) !== changes.length) {
    throw new Error("A reviewed field spans an unsupported Word text boundary. Skip that match and prepare the preview again.");
  }
  const metadata = changes.filter((change) => change.metadata);
  if (!metadata.length) return;
  const edited = new Set<Element>();
  for (const group of indexed.paragraphs) {
    const entries = metadata.filter(({ sourceIndex }) => sourceIndex >= group.start && sourceIndex < group.end);
    if (!entries.length) continue;
    group.nodes.forEach((node) => edited.add(node));
    if (!entries.some(({ collapse }) => collapse) || group.nodes.some((node) => node.textContent?.trim())) continue;
    const preceding = group.breakBefore;
    const breakType = preceding?.getAttributeNS(word, "type");
    if (preceding && ["br", "cr"].includes(preceding.localName) && breakType !== "page" && breakType !== "column"
      && indexed.paragraphs.some((part) => part.owner === group.owner && part.start < group.start)) {
      preceding.parentNode?.removeChild(preceding);
    } else if (group.owner.parentNode && !Array.from(group.owner.getElementsByTagNameNS(word, "*")).some((node) =>
      !["pPr", "r", "t", "rPr", "rFonts", "b", "i", "sz", "color", "jc", "spacing", "ind"].includes(node.localName))
      && Array.from(group.owner.parentNode.childNodes).some((sibling) => sibling !== group.owner && (sibling as Element).localName === "p")) {
      group.owner.parentNode.removeChild(group.owner);
    }
  }
  for (const node of edited) {
    const text = node.textContent ?? "";
    const parent = node.parentNode;
    if (!parent || !text.includes("\n")) continue;
    const [first, ...rest] = text.split("\n");
    node.textContent = first;
    let anchor = node;
    for (const line of rest) {
      const breakNode = indexed.document.createElementNS(word, "w:br");
      parent.insertBefore(breakNode, anchor.nextSibling);
      const runText = indexed.document.createElementNS(word, "w:t");
      runText.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      runText.textContent = line;
      parent.insertBefore(runText, breakNode.nextSibling);
      anchor = runText;
    }
  }
}
