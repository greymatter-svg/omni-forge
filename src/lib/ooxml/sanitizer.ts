import type { Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import { NS, findDescendants, getWAttr, setWAttr } from "./xml-utils";

/**
 * Re-sequences every <wp:docPr id="..."> globally (1..N) so duplicate drawing IDs
 * from merged/reordered sections never trigger Word's file corruption prompt.
 */
export function resequenceDocPrIds(root: XmlNode): number {
  const docPrs = findDescendants(root, "docPr", NS.WP);
  let counter = 1;
  for (const el of docPrs) {
    el.setAttribute("id", String(counter++));
  }
  return docPrs.length;
}

/**
 * Namespaces bookmark IDs within a single chunk BEFORE appending to the merged body,
 * so identically numbered bookmarks across chunks never collide.
 */
export function prefixChunkBookmarkIds(root: XmlNode, chunkPrefix: string): void {
  for (const tag of ["bookmarkStart", "bookmarkEnd"]) {
    for (const el of findDescendants(root, tag, NS.W)) {
      const id = getWAttr(el, "id");
      if (id !== null) {
        setWAttr(el, "id", `${chunkPrefix}_${id}`);
      }
    }
  }
}

/**
 * Pairs matching bookmarkStart/bookmarkEnd elements across the final document,
 * drops any dangling half whose partner was excluded by selective reordering,
 * and re-assigns clean integer IDs (0..N) with unique bookmark names.
 */
export function repairAndReindexBookmarks(root: XmlNode): number {
  const starts = findDescendants(root, "bookmarkStart", NS.W);
  const ends = findDescendants(root, "bookmarkEnd", NS.W);

  const startMap = new Map<string, XmlElement>();
  const endMap = new Map<string, XmlElement>();

  for (const s of starts) {
    const id = getWAttr(s, "id");
    if (id !== null) startMap.set(id, s);
  }
  for (const e of ends) {
    const id = getWAttr(e, "id");
    if (id !== null) endMap.set(id, e);
  }

  let repairedCount = 0;
  let nextIntId = 0;
  const usedNames = new Set<string>();

  for (const s of starts) {
    const oldId = getWAttr(s, "id");
    if (oldId === null || !endMap.has(oldId)) {
      s.parentNode?.removeChild(s);
      repairedCount++;
      continue;
    }

    const matchingEnd = endMap.get(oldId)!;
    const freshId = String(nextIntId++);
    setWAttr(s, "id", freshId);
    setWAttr(matchingEnd, "id", freshId);

    // Deduplicate bookmark names (Word requires unique w:name across the document)
    const rawName = getWAttr(s, "name") ?? `_bm_${freshId}`;
    let uniqueName = rawName;
    let suffix = 2;
    while (usedNames.has(uniqueName.toLowerCase())) {
      uniqueName = `${rawName}_${suffix++}`;
    }
    usedNames.add(uniqueName.toLowerCase());
    setWAttr(s, "name", uniqueName);
  }

  for (const e of ends) {
    const oldId = getWAttr(e, "id");
    if (oldId === null || !startMap.has(oldId)) {
      e.parentNode?.removeChild(e);
      repairedCount++;
    }
  }

  return repairedCount;
}
