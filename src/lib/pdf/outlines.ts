import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFObject,
  PDFRef,
  PDFString,
} from "pdf-lib";
import type { PdfOutlineNode } from "./types";

export interface RemappedOutlineNode {
  title: string;
  targetPageIndex: number;
  children: RemappedOutlineNode[];
}

export function countOutlineNodes(nodes: PdfOutlineNode[]): number {
  let count = 0;
  for (const n of nodes) {
    count += 1 + countOutlineNodes(n.children);
  }
  return count;
}

/**
 * Extracts the bookmark / outline tree from a loaded PDFDocument,
 * resolving direct /Dest arrays, /GoTo actions, and /Dests named destinations
 * back to zero-based source page indices.
 */
export function extractPdfOutlines(doc: PDFDocument): PdfOutlineNode[] {
  const outlinesRoot = doc.catalog.lookupMaybe(PDFName.of("Outlines"), PDFDict);
  if (!outlinesRoot) return [];

  const pageRefToIndex = new Map<string, number>();
  doc.getPages().forEach((page, idx) => {
    pageRefToIndex.set(page.ref.toString(), idx);
  });

  const namedDests = collectNamedDestinations(doc);
  const visited = new Set<string>();

  const walkLevel = (firstRefOrDict: PDFObject | undefined): PdfOutlineNode[] => {
    const result: PdfOutlineNode[] = [];
    let currentObj = firstRefOrDict;

    while (currentObj) {
      if (currentObj instanceof PDFRef) {
        const key = currentObj.toString();
        if (visited.has(key)) break;
        visited.add(key);
      }

      const item = doc.context.lookupMaybe(currentObj, PDFDict);
      if (!item) break;

      const titleObj = doc.context.lookup(item.get(PDFName.of("Title")));
      const title = decodePdfText(titleObj) || "Untitled Bookmark";
      const sourcePageIndex = resolveOutlineItemPageIndex(doc, item, pageRefToIndex, namedDests);
      const children = walkLevel(item.get(PDFName.of("First")));

      result.push({ title, sourcePageIndex, children });
      currentObj = item.get(PDFName.of("Next"));
    }

    return result;
  };

  return walkLevel(outlinesRoot.get(PDFName.of("First")));
}

function decodePdfText(obj: PDFObject | undefined): string {
  if (obj instanceof PDFString || obj instanceof PDFHexString) {
    return obj.decodeText().trim();
  }
  return "";
}

function resolveOutlineItemPageIndex(
  doc: PDFDocument,
  item: PDFDict,
  pageRefToIndex: Map<string, number>,
  namedDests: Map<string, PDFArray>,
): number | null {
  const directDest = item.get(PDFName.of("Dest"));
  if (directDest) {
    const idx = resolveDestObject(doc, directDest, pageRefToIndex, namedDests);
    if (idx !== null) return idx;
  }

  const action = doc.context.lookupMaybe(item.get(PDFName.of("A")), PDFDict);
  if (action) {
    const subType = action.get(PDFName.of("S"));
    if (subType instanceof PDFName && subType === PDFName.of("GoTo")) {
      const actionDest = action.get(PDFName.of("D"));
      if (actionDest) {
        return resolveDestObject(doc, actionDest, pageRefToIndex, namedDests);
      }
    }
  }

  return null;
}

function resolveDestObject(
  doc: PDFDocument,
  destObj: PDFObject,
  pageRefToIndex: Map<string, number>,
  namedDests: Map<string, PDFArray>,
): number | null {
  const resolved = doc.context.lookup(destObj);
  if (resolved instanceof PDFArray && resolved.size() > 0) {
    return resolvePageFromDestArray(resolved, pageRefToIndex);
  }

  let destKey: string | null = null;
  if (resolved instanceof PDFString || resolved instanceof PDFHexString) {
    destKey = resolved.decodeText();
  } else if (resolved instanceof PDFName) {
    destKey = resolved.decodeText();
  }

  if (destKey && namedDests.has(destKey)) {
    return resolvePageFromDestArray(namedDests.get(destKey)!, pageRefToIndex);
  }

  return null;
}

function resolvePageFromDestArray(
  arr: PDFArray,
  pageRefToIndex: Map<string, number>,
): number | null {
  const first = arr.get(0);
  if (first instanceof PDFRef) {
    const idx = pageRefToIndex.get(first.toString());
    if (idx !== undefined) return idx;
  }
  if (first instanceof PDFNumber) {
    const idx = first.asNumber();
    if (idx >= 0) return idx;
  }
  return null;
}

function collectNamedDestinations(doc: PDFDocument): Map<string, PDFArray> {
  const map = new Map<string, PDFArray>();

  // Legacy PDF 1.1 /Dests dictionary on Catalog
  const legacyDests = doc.catalog.lookupMaybe(PDFName.of("Dests"), PDFDict);
  if (legacyDests) {
    for (const [key, val] of legacyDests.entries()) {
      const arr = extractDestArray(doc, val);
      if (arr) map.set(key.decodeText(), arr);
    }
  }

  // Modern /Names -> /Dests name tree
  const namesDict = doc.catalog.lookupMaybe(PDFName.of("Names"), PDFDict);
  const destsTree = namesDict?.lookupMaybe(PDFName.of("Dests"), PDFDict);
  if (destsTree) {
    const walkTree = (node: PDFDict) => {
      const namesArr = node.lookupMaybe(PDFName.of("Names"), PDFArray);
      if (namesArr) {
        for (let i = 0; i + 1 < namesArr.size(); i += 2) {
          const kObj = doc.context.lookup(namesArr.get(i));
          const vObj = namesArr.get(i + 1);
          const key = decodePdfText(kObj);
          const arr = extractDestArray(doc, vObj);
          if (key && arr) map.set(key, arr);
        }
      }
      const kids = node.lookupMaybe(PDFName.of("Kids"), PDFArray);
      if (kids) {
        for (let i = 0; i < kids.size(); i++) {
          const kid = doc.context.lookupMaybe(kids.get(i), PDFDict);
          if (kid) walkTree(kid);
        }
      }
    };
    walkTree(destsTree);
  }

  return map;
}

function extractDestArray(doc: PDFDocument, obj: PDFObject): PDFArray | null {
  const resolved = doc.context.lookup(obj);
  if (resolved instanceof PDFArray) return resolved;
  if (resolved instanceof PDFDict) {
    const d = resolved.lookupMaybe(PDFName.of("D"), PDFArray);
    if (d) return d;
  }
  return null;
}

/**
 * Remaps source outline nodes to new merged page indices, pruning branches
 * whose target pages were completely excluded from the export.
 */
export function remapOutlineTree(
  nodes: PdfOutlineNode[],
  pageIndexMap: Map<number, number>,
): RemappedOutlineNode[] {
  const out: RemappedOutlineNode[] = [];

  for (const node of nodes) {
    const children = remapOutlineTree(node.children, pageIndexMap);
    const mapped =
      node.sourcePageIndex !== null && pageIndexMap.has(node.sourcePageIndex)
        ? pageIndexMap.get(node.sourcePageIndex)!
        : null;

    if (mapped !== null) {
      out.push({ title: node.title, targetPageIndex: mapped, children });
    } else if (children.length > 0) {
      out.push({
        title: node.title,
        targetPageIndex: children[0].targetPageIndex,
        children,
      });
    }
  }

  return out;
}

/**
 * Writes a schema-compliant ISO 32000-1 /Outlines linked tree into mergedDoc
 * and returns total bookmark items written.
 */
export function writePdfOutlines(
  mergedDoc: PDFDocument,
  roots: RemappedOutlineNode[],
): number {
  if (roots.length === 0) return 0;

  const ctx = mergedDoc.context;
  const pages = mergedDoc.getPages();
  const rootDict = PDFDict.withContext(ctx);
  const rootRef = ctx.register(rootDict);
  let totalWritten = 0;

  const buildLevel = (
    nodes: RemappedOutlineNode[],
    parentRef: PDFRef,
  ): { first: PDFRef; last: PDFRef; visibleCount: number } => {
    const items: Array<{ ref: PDFRef; dict: PDFDict; childCount: number }> = [];

    for (const node of nodes) {
      const clampedIdx = Math.max(0, Math.min(pages.length - 1, node.targetPageIndex));
      const pageRef = pages[clampedIdx].ref;

      const dict = PDFDict.withContext(ctx);
      const ref = ctx.register(dict);

      dict.set(PDFName.of("Title"), PDFHexString.fromText(node.title));
      dict.set(PDFName.of("Parent"), parentRef);

      const dest = PDFArray.withContext(ctx);
      dest.push(pageRef);
      dest.push(PDFName.of("Fit"));
      dict.set(PDFName.of("Dest"), dest);

      let childCount = 0;
      if (node.children.length > 0) {
        const sub = buildLevel(node.children, ref);
        dict.set(PDFName.of("First"), sub.first);
        dict.set(PDFName.of("Last"), sub.last);
        dict.set(PDFName.of("Count"), PDFNumber.of(sub.visibleCount));
        childCount = sub.visibleCount;
      }

      totalWritten++;
      items.push({ ref, dict, childCount });
    }

    for (let i = 0; i < items.length; i++) {
      if (i > 0) {
        items[i].dict.set(PDFName.of("Prev"), items[i - 1].ref);
      }
      if (i + 1 < items.length) {
        items[i].dict.set(PDFName.of("Next"), items[i + 1].ref);
      }
    }

    const visibleCount = items.reduce((sum, it) => sum + 1 + it.childCount, 0);
    return {
      first: items[0].ref,
      last: items[items.length - 1].ref,
      visibleCount,
    };
  };

  const built = buildLevel(roots, rootRef);
  rootDict.set(PDFName.of("Type"), PDFName.of("Outlines"));
  rootDict.set(PDFName.of("First"), built.first);
  rootDict.set(PDFName.of("Last"), built.last);
  rootDict.set(PDFName.of("Count"), PDFNumber.of(built.visibleCount));

  mergedDoc.catalog.set(PDFName.of("Outlines"), rootRef);
  mergedDoc.catalog.set(PDFName.of("PageMode"), PDFName.of("UseOutlines"));
  return totalWritten;
}