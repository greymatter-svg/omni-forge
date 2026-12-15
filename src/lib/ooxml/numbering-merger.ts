import type { Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import type { LoadedDocx } from "./docx-parser";
import type { StyleMergeMode } from "./types";
import { bakeThemeIntoSubtree } from "./theme-baker";
import {
  NS,
  findDescendants,
  findFirstChild,
  getWAttr,
  parseXml,
  serializeXml,
  setWAttr,
} from "./xml-utils";

export interface MergedNumberingResult {
  numberingXml: string | null;
  /** docId -> (oldNumId -> newNumId) */
  numIdMaps: Map<string, Map<string, string>>;
}

export async function mergeNumbering(
  docs: LoadedDocx[],
  styleMode: StyleMergeMode,
  styleIdMaps: Map<string, Map<string, string>>,
): Promise<MergedNumberingResult> {
  const numIdMaps = new Map<string, Map<string, string>>();
  const outDom = parseXml(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${NS.W}" xmlns:r="${NS.R}"/>`,
  );
  const outRoot = outDom.documentElement!;

  const allAbstractNums: XmlElement[] = [];
  const allNums: XmlElement[] = [];

  let nextAbstractId = 0;
  let nextNumId = 1;
  let nsidCounter = 0x10000001;
  let hasAnyNumbering = false;

  for (let i = 0; i < docs.length; i++) {
    const doc = docs[i];
    const docNumMap = new Map<string, string>();
    numIdMaps.set(doc.id, docNumMap);

    const raw = await doc.zip.file("word/numbering.xml")?.async("string");
    if (!raw) continue;

    hasAnyNumbering = true;
    const srcDom = parseXml(raw);

    if (styleMode === "keepEach" && i > 0) {
      bakeThemeIntoSubtree(srcDom, doc.theme);
    }

    const styleMap = styleIdMaps.get(doc.id);
    const abstractMap = new Map<string, string>();

    for (const absEl of findDescendants(srcDom, "abstractNum", NS.W)) {
      const oldAbsId = getWAttr(absEl, "abstractNumId");
      if (oldAbsId === null) continue;

      const newAbsId = String(nextAbstractId++);
      abstractMap.set(oldAbsId, newAbsId);

      const imported = outDom.importNode(absEl, true) as XmlElement;
      setWAttr(imported, "abstractNumId", newAbsId);

      const nsid = findFirstChild(imported, "nsid");
      if (nsid) {
        setWAttr(nsid, "val", (nsidCounter++).toString(16).toUpperCase().padStart(8, "0"));
      }

      if (styleMap) {
        for (const pStyle of findDescendants(imported, "pStyle", NS.W)) {
          const val = getWAttr(pStyle, "val");
          if (val && styleMap.has(val)) {
            setWAttr(pStyle, "val", styleMap.get(val)!);
          }
        }
      }

      allAbstractNums.push(imported);
    }

    for (const numEl of findDescendants(srcDom, "num", NS.W)) {
      const oldNumId = getWAttr(numEl, "numId");
      if (oldNumId === null) continue;

      const newNumId = String(nextNumId++);
      docNumMap.set(oldNumId, newNumId);

      const imported = outDom.importNode(numEl, true) as XmlElement;
      setWAttr(imported, "numId", newNumId);

      const absRef = findFirstChild(imported, "abstractNumId");
      if (absRef) {
        const oldRef = getWAttr(absRef, "val");
        if (oldRef !== null && abstractMap.has(oldRef)) {
          setWAttr(absRef, "val", abstractMap.get(oldRef)!);
        }
      }

      allNums.push(imported);
    }
  }

  if (!hasAnyNumbering) {
    return { numberingXml: null, numIdMaps };
  }

  // Strict ECMA-376 schema order: all <w:abstractNum> BEFORE all <w:num>
  for (const absEl of allAbstractNums) outRoot.appendChild(absEl);
  for (const numEl of allNums) outRoot.appendChild(numEl);

  return {
    numberingXml: serializeXml(outDom),
    numIdMaps,
  };
}

export function rewriteSubtreeNumIds(root: XmlNode, numIdMap: Map<string, string>): void {
  if (numIdMap.size === 0) return;
  for (const numIdEl of findDescendants(root, "numId", NS.W)) {
    const val = getWAttr(numIdEl, "val");
    if (val !== null && numIdMap.has(val)) {
      setWAttr(numIdEl, "val", numIdMap.get(val)!);
    }
  }
}

