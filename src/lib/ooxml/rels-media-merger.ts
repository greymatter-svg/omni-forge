import type JSZip from "jszip";
import type { Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import type { LoadedDocx } from "./docx-parser";
import {
  NS,
  findDescendants,
  isElement,
  parseXml,
  serializeXml,
} from "./xml-utils";

export interface RelEntry {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

export const REL_TYPES = {
  STYLES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  NUMBERING: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
  THEME: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  SETTINGS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
  WEB_SETTINGS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings",
  FONT_TABLE: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
  FOOTNOTES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  ENDNOTES: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
  COMMENTS: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  HEADER: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
  FOOTER: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
  IMAGE: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  HYPERLINK: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
} as const;

export function parseRelsXml(xml: string | null): Map<string, RelEntry> {
  const map = new Map<string, RelEntry>();
  if (!xml) return map;
  const dom = parseXml(xml);
  for (const el of findDescendants(dom, "Relationship", NS.REL)) {
    const id = el.getAttribute("Id");
    const type = el.getAttribute("Type");
    const target = el.getAttribute("Target");
    if (!id || !type || !target) continue;
    const targetMode = el.getAttribute("TargetMode") || undefined;
    map.set(id, { id, type, target, targetMode });
  }
  return map;
}

export function buildRelsXml(entries: RelEntry[]): string {
  const dom = parseXml(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.REL}"/>`,
  );
  for (const entry of entries) {
    const el = dom.createElementNS(NS.REL, "Relationship");
    el.setAttribute("Id", entry.id);
    el.setAttribute("Type", entry.type);
    el.setAttribute("Target", entry.target);
    if (entry.targetMode) el.setAttribute("TargetMode", entry.targetMode);
    dom.documentElement!.appendChild(el);
  }
  return serializeXml(dom);
}

export class MediaAndRelsManager {
  private nextRId = 1;
  private nextMediaIdx = 1;
  private nextHeaderIdx = 1;
  private nextFooterIdx = 1;

  private readonly docRels: RelEntry[] = [];
  private readonly sha256ToTarget = new Map<string, string>();
  private readonly writtenFiles = new Map<string, Uint8Array | string>();
  private readonly headerParts: string[] = [];
  private readonly footerParts: string[] = [];
  private readonly extensionsUsed = new Set<string>();

  private emptyHeaderRId: string | null = null;
  private emptyFooterRId: string | null = null;

  public mediaFilesWritten = 0;
  public mediaDuplicatesSaved = 0;
  public imagesTranscoded = 0;

  constructor(
    private readonly deduplicateMedia: boolean,
    private readonly transcodeModernImages: boolean,
  ) {}

  addDocumentRel(type: string, target: string, targetMode?: string): string {
    const id = `rId${this.nextRId++}`;
    this.docRels.push({ id, type, target, targetMode });
    return id;
  }

  getEmptyHeaderRId(): string {
    if (this.emptyHeaderRId) return this.emptyHeaderRId;
    const target = "header_empty.xml";
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="${NS.W}"><w:p/></w:hdr>`;
    this.writtenFiles.set(`word/${target}`, xml);
    this.headerParts.push(`/word/${target}`);
    this.emptyHeaderRId = this.addDocumentRel(REL_TYPES.HEADER, target);
    return this.emptyHeaderRId;
  }

  getEmptyFooterRId(): string {
    if (this.emptyFooterRId) return this.emptyFooterRId;
    const target = "footer_empty.xml";
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="${NS.W}"><w:p/></w:ftr>`;
    this.writtenFiles.set(`word/${target}`, xml);
    this.footerParts.push(`/word/${target}`);
    this.emptyFooterRId = this.addDocumentRel(REL_TYPES.FOOTER, target);
    return this.emptyFooterRId;
  }

  /**
   * Rewrites every r:id / r:embed / r:link inside a subtree, copying referenced
   * media, hyperlinks, headers, and footers from the source document.
   */
  async rewriteSubtreeRels(
    root: XmlNode,
    srcDoc: LoadedDocx,
    srcRels: Map<string, RelEntry>,
    targetRelList: RelEntry[],
    nextIdAlloc: () => string,
    perSourceCache: Map<string, string>,
    transformHeaderFooterDom?: (domXml: XmlNode) => void,
  ): Promise<void> {
    const elements: XmlElement[] = [];
    const walk = (node: XmlNode) => {
      if (isElement(node)) elements.push(node);
      const children = node.childNodes;
      for (let i = 0; i < children.length; i++) {
        const child = children.item(i);
        if (child) walk(child);
      }
    };
    walk(root);

    for (const el of elements) {
      for (const localAttr of ["embed", "id", "link"]) {
        const oldRId =
          el.getAttributeNS(NS.R, localAttr) ||
          el.getAttribute(`r:${localAttr}`);
        if (!oldRId) continue;

        const rel = srcRels.get(oldRId);
        if (!rel) continue;

        const cacheKey = `${srcDoc.id}::${oldRId}`;
        let newRId = perSourceCache.get(cacheKey);

        if (!newRId) {
          if (rel.targetMode === "External") {
            newRId = nextIdAlloc();
            targetRelList.push({
              id: newRId,
              type: rel.type,
              target: rel.target,
              targetMode: "External",
            });
          } else if (rel.type === REL_TYPES.HEADER || rel.type === REL_TYPES.FOOTER) {
            newRId = await this.copyHeaderOrFooter(
              srcDoc,
              rel,
              targetRelList,
              nextIdAlloc,
              transformHeaderFooterDom,
            );
          } else {
            const mediaTarget = await this.copyMediaOrPart(srcDoc.zip, rel.target);
            if (!mediaTarget) continue;
            newRId = nextIdAlloc();
            targetRelList.push({
              id: newRId,
              type: rel.type,
              target: mediaTarget,
            });
          }
          if (newRId) perSourceCache.set(cacheKey, newRId);
        }

        if (newRId) {
          el.setAttributeNS(NS.R, `r:${localAttr}`, newRId);
        }
      }
    }
  }

  private async copyHeaderOrFooter(
    srcDoc: LoadedDocx,
    rel: RelEntry,
    targetRelList: RelEntry[],
    nextIdAlloc: () => string,
    transformDom?: (domXml: XmlNode) => void,
  ): Promise<string | undefined> {
    const srcPath = resolveWordPath(rel.target);
    const xmlStr = await srcDoc.zip.file(srcPath)?.async("string");
    if (!xmlStr) return undefined;

    const isHeader = rel.type === REL_TYPES.HEADER;
    const newFilename = isHeader
      ? `header_m${this.nextHeaderIdx++}.xml`
      : `footer_m${this.nextFooterIdx++}.xml`;

    const dom = parseXml(xmlStr);
    transformDom?.(dom);

    // Also copy any nested rels (e.g., logo image or hyperlink inside the header/footer)
    const srcBaseName = srcPath.replace(/^word\//, "");
    const nestedRelsRaw = await srcDoc.zip.file(`word/_rels/${srcBaseName}.rels`)?.async("string");
    if (nestedRelsRaw) {
      const nestedSrcRels = parseRelsXml(nestedRelsRaw);
      const nestedOutRels: RelEntry[] = [];
      let nestedCounter = 1;
      const nestedCache = new Map<string, string>();
      await this.rewriteSubtreeRels(
        dom,
        srcDoc,
        nestedSrcRels,
        nestedOutRels,
        () => `rId${nestedCounter++}`,
        nestedCache,
      );
      if (nestedOutRels.length > 0) {
        this.writtenFiles.set(`word/_rels/${newFilename}.rels`, buildRelsXml(nestedOutRels));
      }
    }

    this.writtenFiles.set(`word/${newFilename}`, serializeXml(dom));
    if (isHeader) {
      this.headerParts.push(`/word/${newFilename}`);
    } else {
      this.footerParts.push(`/word/${newFilename}`);
    }

    const newRId = nextIdAlloc();
    targetRelList.push({
      id: newRId,
      type: rel.type,
      target: newFilename,
    });
    return newRId;
  }

  private async copyMediaOrPart(zip: JSZip, relTarget: string): Promise<string | null> {
    const fullPath = resolveWordPath(relTarget);
    const file = zip.file(fullPath);
    if (!file) return null;

    let bytes = await file.async("uint8array");
    let ext = getExtension(fullPath);

    if (this.transcodeModernImages && isWebpOrAvif(bytes)) {
      const converted = await tryTranscodeToPng(bytes);
      if (converted) {
        bytes = converted;
        ext = "png";
        this.imagesTranscoded++;
      }
    }

    if (this.deduplicateMedia) {
      const hash = await sha256Hex(bytes);
      const existing = this.sha256ToTarget.get(hash);
      if (existing) {
        this.mediaDuplicatesSaved++;
        return existing;
      }
      const target = `media/m_asset_${this.nextMediaIdx++}.${ext}`;
      this.sha256ToTarget.set(hash, target);
      this.writtenFiles.set(`word/${target}`, bytes);
      this.extensionsUsed.add(ext);
      this.mediaFilesWritten++;
      return target;
    }

    const target = `media/m_asset_${this.nextMediaIdx++}.${ext}`;
    this.writtenFiles.set(`word/${target}`, bytes);
    this.extensionsUsed.add(ext);
    this.mediaFilesWritten++;
    return target;
  }

  getDocumentRels(): RelEntry[] {
    return this.docRels;
  }

  allocateDocRId = (): string => `rId${this.nextRId++}`;

  getWrittenFiles(): Map<string, Uint8Array | string> {
    return this.writtenFiles;
  }

  getHeaderParts(): string[] {
    return this.headerParts;
  }

  getFooterParts(): string[] {
    return this.footerParts;
  }

  getExtensionsUsed(): Set<string> {
    return this.extensionsUsed;
  }
}

function resolveWordPath(target: string): string {
  const cleaned = target.replace(/^\/+/, "");
  if (cleaned.startsWith("word/")) return cleaned;
  return `word/${cleaned}`;
}

function getExtension(path: string): string {
  const idx = path.lastIndexOf(".");
  if (idx === -1) return "bin";
  return path.slice(idx + 1).toLowerCase();
}

export function isWebpOrAvif(bytes: Uint8Array): boolean {
  // WebP: "RIFF" .... "WEBP"
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return true;
  }
  // AVIF: .... "ftypavif" or "ftypavis"
  if (
    bytes.length >= 12 &&
    bytes[4] === 0x66 &&
    bytes[5] === 0x74 &&
    bytes[6] === 0x79 &&
    bytes[7] === 0x70 &&
    bytes[8] === 0x61 &&
    bytes[9] === 0x76 &&
    bytes[10] === 0x69 &&
    (bytes[11] === 0x66 || bytes[11] === 0x73)
  ) {
    return true;
  }
  return false;
}

async function tryTranscodeToPng(bytes: Uint8Array): Promise<Uint8Array | null> {
  if (typeof OffscreenCanvas === "undefined" || typeof createImageBitmap === "undefined") {
    return null;
  }
  try {
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const blob = new Blob([copy.buffer]);
    const bitmap = await createImageBitmap(blob);
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      bitmap.close();
      return null;
    }
    ctx.drawImage(bitmap, 0, 0);
    bitmap.close();
    const outBlob = await canvas.convertToBlob({ type: "image/png" });
    return new Uint8Array(await outBlob.arrayBuffer());
  } catch {
    return null;
  }
}

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const digest = await globalThis.crypto.subtle.digest("SHA-256", copy.buffer);
  const view = new Uint8Array(digest);
  let hex = "";
  for (let i = 0; i < view.length; i++) {
    hex += view[i].toString(16).padStart(2, "0");
  }
  return hex;
}

