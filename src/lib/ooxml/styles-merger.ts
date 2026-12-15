import type { Document as XmlDocument, Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import type { LoadedDocx } from "./docx-parser";
import type { StyleMergeMode } from "./types";
import { bakeThemeIntoSubtree } from "./theme-baker";
import {
  NS,
  createWElement,
  findDescendants,
  findFirstChild,
  getWAttr,
  parseXml,
  removeWAttr,
  serializeXml,
  setWAttr,
} from "./xml-utils";

export interface MergedStylesResult {
  stylesXml: string;
  /** docId -> (oldStyleId -> newStyleId) */
  styleIdMaps: Map<string, Map<string, string>>;
  /** docId -> explicit paragraph styleId to tag unstyled <w:p> elements (keepEach mode) */
  defaultParagraphStyleMap: Map<string, string>;
}

const MINIMAL_STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${NS.W}" xmlns:r="${NS.R}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>`;

export async function mergeStyles(
  docs: LoadedDocx[],
  mode: StyleMergeMode,
  fontMap: Record<string, string>,
): Promise<MergedStylesResult> {
  const styleIdMaps = new Map<string, Map<string, string>>();
  const defaultParagraphStyleMap = new Map<string, string>();

  if (docs.length === 0) {
    return { stylesXml: MINIMAL_STYLES_XML, styleIdMaps, defaultParagraphStyleMap };
  }

  const baseRaw = (await docs[0].zip.file("word/styles.xml")?.async("string")) ?? MINIMAL_STYLES_XML;
  const baseDom = parseXml(baseRaw);
  const baseRoot = baseDom.documentElement!;

  const existingBaseIds = new Set<string>();
  const doc0Map = new Map<string, string>();
  for (const styleEl of findDescendants(baseDom, "style", NS.W)) {
    const id = getWAttr(styleEl, "styleId");
    if (id) {
      existingBaseIds.add(id);
      doc0Map.set(id, id);
    }
  }
  styleIdMaps.set(docs[0].id, doc0Map);

  for (let i = 1; i < docs.length; i++) {
    const doc = docs[i];
    const idMap = new Map<string, string>();
    styleIdMaps.set(doc.id, idMap);

    const raw = await doc.zip.file("word/styles.xml")?.async("string");
    if (!raw) continue;

    const srcDom = parseXml(raw);

    if (mode === "unifyFirst") {
      // Reuse Doc 0's styles whenever styleId matches; only import missing custom styles
      for (const styleEl of findDescendants(srcDom, "style", NS.W)) {
        const oldId = getWAttr(styleEl, "styleId");
        if (!oldId) continue;
        idMap.set(oldId, oldId);

        if (!existingBaseIds.has(oldId)) {
          const imported = baseDom.importNode(styleEl, true) as XmlElement;
          removeWAttr(imported, "default");
          baseRoot.appendChild(imported);
          existingBaseIds.add(oldId);
        }
      }
      continue;
    }

    // "keepEach" mode: bake Doc i's theme colors/fonts and namespace all styles
    bakeThemeIntoSubtree(srcDom, doc.theme);
    const prefix = `d${i + 1}_`;

    // 1. Materialize Doc i's <w:docDefaults> into a synthetic base style
    const docBaseId = `${prefix}DocBase`;
    const docDefaults = findFirstChild(srcDom.documentElement!, "docDefaults");
    let hasDocBase = false;

    if (docDefaults) {
      const rPrDefault = findFirstChild(docDefaults, "rPrDefault");
      const pPrDefault = findFirstChild(docDefaults, "pPrDefault");
      const rPr = rPrDefault ? findFirstChild(rPrDefault, "rPr") : null;
      const pPr = pPrDefault ? findFirstChild(pPrDefault, "pPr") : null;

      if (rPr || pPr) {
        const baseStyle = createWElement(baseDom, "style");
        setWAttr(baseStyle, "type", "paragraph");
        setWAttr(baseStyle, "customStyle", "1");
        setWAttr(baseStyle, "styleId", docBaseId);

        const nameEl = createWElement(baseDom, "name");
        setWAttr(nameEl, "val", `Doc ${i + 1} Base Defaults`);
        baseStyle.appendChild(nameEl);

        if (pPr) baseStyle.appendChild(baseDom.importNode(pPr, true));
        if (rPr) baseStyle.appendChild(baseDom.importNode(rPr, true));

        baseRoot.appendChild(baseStyle);
        hasDocBase = true;
      }
    }

    // 2. Collect all style IDs first so basedOn/next/link references resolve cleanly
    const srcStyles = findDescendants(srcDom, "style", NS.W);
    let defaultParaStyleNewId: string | null = null;

    for (const styleEl of srcStyles) {
      const oldId = getWAttr(styleEl, "styleId");
      if (!oldId) continue;
      const newId = `${prefix}${oldId}`;
      idMap.set(oldId, newId);

      const type = getWAttr(styleEl, "type");
      const isDefault = getWAttr(styleEl, "default") === "1";
      if (type === "paragraph" && (isDefault || (oldId === "Normal" && !defaultParaStyleNewId))) {
        defaultParaStyleNewId = newId;
      }
    }

    if (defaultParaStyleNewId) {
      defaultParagraphStyleMap.set(doc.id, defaultParaStyleNewId);
    } else if (hasDocBase) {
      defaultParagraphStyleMap.set(doc.id, docBaseId);
    }

    // 3. Import and rewrite every style
    for (const styleEl of srcStyles) {
      const oldId = getWAttr(styleEl, "styleId");
      if (!oldId) continue;

      const imported = baseDom.importNode(styleEl, true) as XmlElement;
      const newId = idMap.get(oldId)!;
      setWAttr(imported, "styleId", newId);
      removeWAttr(imported, "default");

      const nameEl = findFirstChild(imported, "name");
      if (nameEl) {
        const oldName = getWAttr(nameEl, "val") ?? oldId;
        setWAttr(nameEl, "val", `${oldName} (Doc ${i + 1})`);
      }

      for (const refTag of ["basedOn", "next", "link"]) {
        const refEl = findFirstChild(imported, refTag);
        if (!refEl) continue;
        const target = getWAttr(refEl, "val");
        if (target && idMap.has(target)) {
          setWAttr(refEl, "val", idMap.get(target)!);
        }
      }

      // Chain root paragraph styles to Doc i's materialized docDefaults
      const type = getWAttr(imported, "type");
      if (hasDocBase && type === "paragraph" && !findFirstChild(imported, "basedOn")) {
        const basedOn = createWElement(baseDom, "basedOn");
        setWAttr(basedOn, "val", docBaseId);
        const nameNode = findFirstChild(imported, "name");
        if (nameNode && nameNode.nextSibling) {
          imported.insertBefore(basedOn, nameNode.nextSibling);
        } else {
          imported.appendChild(basedOn);
        }
      }

      baseRoot.appendChild(imported);
    }
  }

  applyFontMapToSubtree(baseDom, fontMap);

  return {
    stylesXml: serializeXml(baseDom),
    styleIdMaps,
    defaultParagraphStyleMap,
  };
}

export function rewriteSubtreeStyleRefs(
  root: XmlNode,
  ownerDoc: XmlDocument,
  styleIdMap: Map<string, string>,
  fallbackParagraphStyleId?: string,
): void {
  for (const tag of ["pStyle", "rStyle", "tblStyle"]) {
    for (const el of findDescendants(root, tag, NS.W)) {
      const val = getWAttr(el, "val");
      if (val && styleIdMap.has(val)) {
        setWAttr(el, "val", styleIdMap.get(val)!);
      }
    }
  }

  if (fallbackParagraphStyleId) {
    for (const p of findDescendants(root, "p", NS.W)) {
      let pPr = findFirstChild(p, "pPr");
      const existingPStyle = pPr ? findFirstChild(pPr, "pStyle") : null;
      if (existingPStyle) continue;

      if (!pPr) {
        pPr = createWElement(ownerDoc, "pPr");
        if (p.firstChild) {
          p.insertBefore(pPr, p.firstChild);
        } else {
          p.appendChild(pPr);
        }
      }

      const pStyle = createWElement(ownerDoc, "pStyle");
      setWAttr(pStyle, "val", fallbackParagraphStyleId);
      if (pPr.firstChild) {
        pPr.insertBefore(pStyle, pPr.firstChild);
      } else {
        pPr.appendChild(pStyle);
      }
    }
  }
}

export function applyFontMapToSubtree(root: XmlNode, fontMap: Record<string, string>): void {
  const entries = Object.entries(fontMap).filter(([, replacement]) => Boolean(replacement?.trim()));
  if (entries.length === 0) return;

  const lookup = new Map<string, string>();
  for (const [src, dst] of entries) {
    lookup.set(src.toLowerCase(), dst.trim());
  }

  for (const rFonts of findDescendants(root, "rFonts", NS.W)) {
    let remapped = false;
    for (const attr of ["ascii", "hAnsi", "cs", "eastAsia"]) {
      const current = getWAttr(rFonts, attr);
      if (!current) continue;
      const target = lookup.get(current.toLowerCase());
      if (target) {
        setWAttr(rFonts, attr, target);
        remapped = true;
      }
    }
    if (remapped) {
      removeWAttr(rFonts, "asciiTheme");
      removeWAttr(rFonts, "hAnsiTheme");
      removeWAttr(rFonts, "eastAsiaTheme");
      removeWAttr(rFonts, "cstheme");
    }
  }
}

