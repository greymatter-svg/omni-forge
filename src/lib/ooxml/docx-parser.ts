import JSZip from "jszip";
import type { Document as XmlDocument, Element as XmlElement } from "@xmldom/xmldom";
import type { PageGeometry, ParsedDocSummary, SectionChunkMeta } from "./types";
import { parseThemeXml, type ResolvedTheme } from "./theme-baker";
import {
  NS,
  countWords,
  extractText,
  findDescendants,
  findFirstChild,
  getChildElements,
  getWAttr,
  parseXml,
  serializeXml,
} from "./xml-utils";

export interface StoredSectionChunk {
  meta: SectionChunkMeta;
  /** Serialized XML strings of top-level body nodes (<w:p>, <w:tbl>, <w:sdt>, etc.) */
  nodeXmlList: string[];
  /** Governing <w:sectPr> XML for this chunk (cloned from its own section break or doc body) */
  sectPrXml: string | null;
  /** Whether the original source had an explicit section break immediately after this chunk */
  hadExplicitSectionBreak: boolean;
}

export interface LoadedDocx {
  id: string;
  name: string;
  sizeBytes: number;
  colorTag: string;
  zip: JSZip;
  theme: ResolvedTheme;
  summary: ParsedDocSummary;
  chunks: StoredSectionChunk[];
}

const DOC_COLORS = ["#f97316", "#3b82f6", "#10b981", "#a855f7", "#ec4899", "#eab308"];

export async function parseDocxBuffer(
  buffer: ArrayBuffer,
  name: string,
  docIndex: number,
): Promise<LoadedDocx> {
  const zip = await JSZip.loadAsync(buffer);
  const docId = `doc-${docIndex + 1}-${Date.now().toString(36)}`;
  const colorTag = DOC_COLORS[docIndex % DOC_COLORS.length];
  const warnings: string[] = [];

  const docXmlStr = await zip.file("word/document.xml")?.async("string");
  if (!docXmlStr) {
    throw new Error(`"${name}" is not a valid .docx file (missing word/document.xml).`);
  }

  const stylesXmlStr = (await zip.file("word/styles.xml")?.async("string")) ?? null;
  const themeXmlStr = (await zip.file("word/theme/theme1.xml")?.async("string")) ?? null;
  const theme = parseThemeXml(themeXmlStr);

  const headingMap = stylesXmlStr ? buildHeadingStyleMap(parseXml(stylesXmlStr)) : new Map<string, number>();
  const docDom = parseXml(docXmlStr);
  const body = findDescendants(docDom, "body", NS.W)[0];
  if (!body) {
    throw new Error(`"${name}" has no <w:body> element.`);
  }

  // Extract body-level trailing <w:sectPr>
  const bodyChildren = getChildElements(body);
  let trailingSectPr: XmlElement | null = null;
  const contentNodes: XmlElement[] = [];

  for (const child of bodyChildren) {
    if (child.localName === "sectPr") {
      trailingSectPr = child;
    } else {
      contentNodes.push(child);
    }
  }

  // Determine the best heading split level (prefer H1; fall back to H2 if no H1 exists)
  const detectedLevels = new Set<number>();
  for (const node of contentNodes) {
    const lvl = getParagraphHeadingLevel(node, headingMap);
    if (lvl !== null) detectedLevels.add(lvl);
  }
  const splitHeadingLevel = detectedLevels.has(1) ? 1 : detectedLevels.has(2) ? 2 : null;

  // Step 1: Group content nodes into raw OOXML sections (bounded by explicit <w:pPr><w:sectPr>)
  interface RawSection {
    nodes: XmlElement[];
    sectPr: XmlElement | null;
    explicitBreak: boolean;
  }

  const rawSections: RawSection[] = [];
  let currentNodes: XmlElement[] = [];

  for (const node of contentNodes) {
    const embeddedSectPr = getEmbeddedSectPr(node);
    if (embeddedSectPr) {
      // Strip embedded <w:sectPr> from the paragraph clone; we store it as the section's governing sectPr
      const cleanNode = node.cloneNode(true) as XmlElement;
      const pPr = findFirstChild(cleanNode, "pPr");
      const sectInClone = pPr ? findFirstChild(pPr, "sectPr") : null;
      if (pPr && sectInClone) pPr.removeChild(sectInClone);

      // Keep paragraph if it has text, drawings, or other content; drop pure empty section-break holders
      if (hasMeaningfulContent(cleanNode)) {
        currentNodes.push(cleanNode);
      }

      rawSections.push({
        nodes: currentNodes,
        sectPr: embeddedSectPr,
        explicitBreak: true,
      });
      currentNodes = [];
    } else {
      currentNodes.push(node);
    }
  }

  if (currentNodes.length > 0 || rawSections.length === 0) {
    rawSections.push({
      nodes: currentNodes,
      sectPr: trailingSectPr,
      explicitBreak: false,
    });
  }

  // Step 2: Further subdivide each OOXML section at top-level headings (never inside <w:tbl> or <w:sdt>)
  const chunks: StoredSectionChunk[] = [];
  let chunkCounter = 0;

  for (const raw of rawSections) {
    const subGroups: Array<{ nodes: XmlElement[]; headingTitle: string | null; headingLevel: number | null }> = [];
    let bucket: XmlElement[] = [];
    let bucketTitle: string | null = null;
    let bucketLevel: number | null = null;

    for (const node of raw.nodes) {
      const lvl = splitHeadingLevel !== null ? getParagraphHeadingLevel(node, headingMap) : null;
      if (lvl === splitHeadingLevel && bucket.length > 0) {
        subGroups.push({ nodes: bucket, headingTitle: bucketTitle, headingLevel: bucketLevel });
        bucket = [node];
        bucketTitle = extractText(node) || null;
        bucketLevel = lvl;
      } else {
        if (bucket.length === 0 && lvl === splitHeadingLevel) {
          bucketTitle = extractText(node) || null;
          bucketLevel = lvl;
        }
        bucket.push(node);
      }
    }

    if (bucket.length > 0 || subGroups.length === 0) {
      subGroups.push({ nodes: bucket, headingTitle: bucketTitle, headingLevel: bucketLevel });
    }

    const sectPrXml = raw.sectPr ? serializeXml(raw.sectPr) : null;
    const geometry = parsePageGeometry(raw.sectPr);
    const hasHeader = raw.sectPr ? findDescendants(raw.sectPr, "headerReference", NS.W).length > 0 : false;
    const hasFooter = raw.sectPr ? findDescendants(raw.sectPr, "footerReference", NS.W).length > 0 : false;

    subGroups.forEach((group, subIdx) => {
      const isLastSub = subIdx === subGroups.length - 1;
      const fullText = group.nodes.map((n) => extractText(n)).join(" ").trim();
      const words = countWords(fullText);
      const paragraphCount = group.nodes.filter((n) => n.localName === "p").length;
      const tableCount = group.nodes.filter((n) => n.localName === "tbl").length;

      let imageCount = 0;
      let footnoteCount = 0;
      for (const n of group.nodes) {
        imageCount += findDescendants(n, "blip", NS.A).length;
        footnoteCount += findDescendants(n, "footnoteReference", NS.W).length;
      }

      const fallbackTitle =
        group.headingTitle ||
        deriveTitleFromText(fullText) ||
        (chunkCounter === 0 ? `${name.replace(/\.docx$/i, "")} — Intro` : `Section ${chunkCounter + 1}`);

      const meta: SectionChunkMeta = {
        id: `${docId}::sec-${chunkCounter}`,
        docId,
        docName: name,
        sourceIndex: chunkCounter,
        title: truncate(fallbackTitle, 72),
        previewText: truncate(fullText, 140),
        headingLevel: group.headingLevel,
        wordCount: words,
        paragraphCount,
        tableCount,
        imageCount,
        footnoteCount,
        hasHeader,
        hasFooter,
        geometry,
      };

      chunks.push({
        meta,
        nodeXmlList: group.nodes.map((n) => serializeXml(n)),
        sectPrXml,
        hadExplicitSectionBreak: isLastSub && raw.explicitBreak,
      });

      chunkCounter++;
    });
  }

  const fonts = collectDocumentFonts(docDom, stylesXmlStr ? parseXml(stylesXmlStr) : null, theme);
  const totalWords = chunks.reduce((sum, c) => sum + c.meta.wordCount, 0);

  if (zip.file("word/comments.xml")) {
    warnings.push("Contains Word comments (will be re-indexed cleanly on export).");
  }

  const summary: ParsedDocSummary = {
    id: docId,
    name,
    sizeBytes: buffer.byteLength,
    colorTag,
    sectionCount: chunks.length,
    totalWords,
    fonts,
    sections: chunks.map((c) => c.meta),
    warnings,
  };

  return { id: docId, name, sizeBytes: buffer.byteLength, colorTag, zip, theme, summary, chunks };
}

function buildHeadingStyleMap(stylesDom: XmlDocument): Map<string, number> {
  const map = new Map<string, number>();
  for (const styleEl of findDescendants(stylesDom, "style", NS.W)) {
    const styleId = getWAttr(styleEl, "styleId");
    if (!styleId) continue;

    // 1. Check explicit <w:pPr><w:outlineLvl w:val="0"/>
    const pPr = findFirstChild(styleEl, "pPr");
    const outline = pPr ? findFirstChild(pPr, "outlineLvl") : null;
    const outlineVal = outline ? getWAttr(outline, "val") : null;
    if (outlineVal !== null && /^\d+$/.test(outlineVal)) {
      const level = parseInt(outlineVal, 10) + 1; // 0 -> H1, 1 -> H2
      if (level >= 1 && level <= 6) {
        map.set(styleId, level);
        continue;
      }
    }

    // 2. Fallback: style name or ID matching Heading 1..6
    const nameEl = findFirstChild(styleEl, "name");
    const nameVal = (nameEl ? getWAttr(nameEl, "val") : "") ?? "";
    const match = /^(?:heading|Heading)\s*([1-6])$/i.exec(nameVal.trim()) || /^Heading([1-6])$/i.exec(styleId);
    if (match) {
      map.set(styleId, parseInt(match[1], 10));
    }
  }
  return map;
}

function getParagraphHeadingLevel(node: XmlElement, headingMap: Map<string, number>): number | null {
  if (node.localName !== "p") return null;
  const pPr = findFirstChild(node, "pPr");
  if (!pPr) return null;

  const directOutline = findFirstChild(pPr, "outlineLvl");
  const directVal = directOutline ? getWAttr(directOutline, "val") : null;
  if (directVal !== null && /^\d+$/.test(directVal)) {
    const level = parseInt(directVal, 10) + 1;
    if (level >= 1 && level <= 6) return level;
  }

  const pStyle = findFirstChild(pPr, "pStyle");
  const styleId = pStyle ? getWAttr(pStyle, "val") : null;
  if (!styleId) return null;

  if (headingMap.has(styleId)) return headingMap.get(styleId)!;
  const fallback = /^Heading([1-6])$/i.exec(styleId);
  return fallback ? parseInt(fallback[1], 10) : null;
}

function getEmbeddedSectPr(node: XmlElement): XmlElement | null {
  if (node.localName !== "p") return null;
  const pPr = findFirstChild(node, "pPr");
  return pPr ? findFirstChild(pPr, "sectPr") : null;
}

function hasMeaningfulContent(p: XmlElement): boolean {
  if (extractText(p).length > 0) return true;
  if (findDescendants(p, "drawing", NS.W).length > 0) return true;
  if (findDescendants(p, "pict", NS.W).length > 0) return true;
  return false;
}

export function parsePageGeometry(sectPr: XmlElement | null): PageGeometry {
  const pgSz = sectPr ? findFirstChild(sectPr, "pgSz") : null;
  const widthTwips = parseInt(pgSz ? (getWAttr(pgSz, "w") ?? "12240") : "12240", 10);
  const heightTwips = parseInt(pgSz ? (getWAttr(pgSz, "h") ?? "15840") : "15840", 10);
  const orientAttr = pgSz ? getWAttr(pgSz, "orient") : null;
  const orientation = orientAttr === "landscape" || widthTwips > heightTwips ? "landscape" : "portrait";

  const shortSide = Math.min(widthTwips, heightTwips);
  const longSide = Math.max(widthTwips, heightTwips);

  let label = "Custom";
  if (Math.abs(shortSide - 12240) < 120 && Math.abs(longSide - 15840) < 120) {
    label = "Letter";
  } else if (Math.abs(shortSide - 11906) < 120 && Math.abs(longSide - 16838) < 120) {
    label = "A4";
  } else if (Math.abs(shortSide - 12240) < 120 && Math.abs(longSide - 20160) < 120) {
    label = "Legal";
  }

  return { widthTwips, heightTwips, orientation, label };
}

function collectDocumentFonts(
  docDom: XmlDocument,
  stylesDom: XmlDocument | null,
  theme: ResolvedTheme,
): string[] {
  const found = new Set<string>();
  const scan = (dom: XmlDocument) => {
    for (const rFonts of findDescendants(dom, "rFonts", NS.W)) {
      for (const attr of ["ascii", "hAnsi", "cs", "eastAsia"]) {
        const val = getWAttr(rFonts, attr)?.trim();
        if (val) found.add(val);
      }
      const themeRef = getWAttr(rFonts, "asciiTheme") || getWAttr(rFonts, "hAnsiTheme");
      if (themeRef?.startsWith("major") && theme.majorLatin) found.add(theme.majorLatin);
      if (themeRef?.startsWith("minor") && theme.minorLatin) found.add(theme.minorLatin);
    }
  };
  scan(docDom);
  if (stylesDom) scan(stylesDom);
  return Array.from(found).sort((a, b) => a.localeCompare(b));
}

function deriveTitleFromText(text: string): string | null {
  if (!text) return null;
  const sentence = text.split(/[.!?\n]/)[0]?.trim();
  return sentence ? truncate(sentence, 64) : null;
}

function truncate(str: string, max: number): string {
  return str.length > max ? `${str.slice(0, max - 1).trimEnd()}…` : str;
}

