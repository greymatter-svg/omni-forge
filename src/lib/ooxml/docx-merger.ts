import JSZip from "jszip";
import type { Document as XmlDocument, Element as XmlElement } from "@xmldom/xmldom";
import type { LoadedDocx, StoredSectionChunk } from "./docx-parser";
import type { MergeOptions, MergeStats } from "./types";
import { bakeThemeIntoSubtree } from "./theme-baker";
import { applyFontMapToSubtree, mergeStyles, rewriteSubtreeStyleRefs } from "./styles-merger";
import { mergeNumbering, rewriteSubtreeNumIds } from "./numbering-merger";
import { NotesCollector } from "./notes-merger";
import {
  MediaAndRelsManager,
  REL_TYPES,
  buildRelsXml,
  parseRelsXml,
  type RelEntry,
} from "./rels-media-merger";
import {
  prefixChunkBookmarkIds,
  repairAndReindexBookmarks,
  resequenceDocPrIds,
} from "./sanitizer";
import {
  NS,
  createWElement,
  findDescendants,
  findFirstChild,
  getWAttr,
  parseXml,
  serializeXml,
  setWAttr,
} from "./xml-utils";

export interface MergeOutput {
  bytes: Uint8Array;
  stats: MergeStats;
}

interface WordSectionGroup {
  doc: LoadedDocx;
  sectPrXml: string;
  breakBefore: "nextPage" | "continuous" | "preserve";
  items: Array<{ chunk: StoredSectionChunk; globalIdx: number }>;
}

const MIME_BY_EXT: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  svg: "image/svg+xml",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
  webp: "image/webp",
  rels: "application/vnd.openxmlformats-package.relationships+xml",
  xml: "application/xml",
};

const DEFAULT_SECT_PR = `<w:sectPr xmlns:w="${NS.W}" xmlns:r="${NS.R}">
  <w:pgSz w:w="12240" w:h="15840"/>
  <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
</w:sectPr>`;

export async function mergeDocxFiles(
  loadedDocs: LoadedDocx[],
  options: MergeOptions,
): Promise<MergeOutput> {
  // Resolve ordered sections
  const chunkLookup = new Map<string, { doc: LoadedDocx; chunk: StoredSectionChunk }>();
  for (const doc of loadedDocs) {
    for (const chunk of doc.chunks) {
      chunkLookup.set(chunk.meta.id, { doc, chunk });
    }
  }

  const selected: Array<{ doc: LoadedDocx; chunk: StoredSectionChunk }> = [];
  for (const secId of options.orderedSectionIds) {
    const found = chunkLookup.get(secId);
    if (found) selected.push(found);
  }

  if (selected.length === 0) {
    throw new Error("No sections selected to merge.");
  }

  // Build ordered list of unique participating documents (first selected section's doc acts as base)
  const participatingDocs: LoadedDocx[] = [];
  const seenDocIds = new Set<string>();
  for (const item of selected) {
    if (!seenDocIds.has(item.doc.id)) {
      seenDocIds.add(item.doc.id);
      participatingDocs.push(item.doc);
    }
  }
  const baseDoc = participatingDocs[0];

  // Group consecutive chunks that belong to the same document & identical page geometry
  // so headings inside the same document flow naturally without artificial page breaks.
  const wordSections: WordSectionGroup[] = [];
  for (let idx = 0; idx < selected.length; idx++) {
    const { doc, chunk } = selected[idx];
    const sectPrXml = chunk.sectPrXml ?? DEFAULT_SECT_PR;
    const prevGroup = wordSections[wordSections.length - 1];

    const canCoalesce =
      Boolean(prevGroup) &&
      options.breakMode !== "nextPage" &&
      prevGroup.doc.id === doc.id &&
      prevGroup.sectPrXml === sectPrXml;

    if (canCoalesce) {
      prevGroup.items.push({ chunk, globalIdx: idx });
      continue;
    }

    let breakBefore: "nextPage" | "continuous" | "preserve" = "preserve";
    if (prevGroup) {
      if (options.breakMode === "nextPage") {
        breakBefore = "nextPage";
      } else if (options.breakMode === "continuous") {
        breakBefore = "continuous";
      } else if (options.breakMode === "betweenDocs") {
        breakBefore = prevGroup.doc.id !== doc.id ? "nextPage" : "preserve";
      } else {
        breakBefore = "preserve";
      }
    }

    wordSections.push({
      doc,
      sectPrXml,
      breakBefore,
      items: [{ chunk, globalIdx: idx }],
    });
  }

  // Parse each participating document's document.xml.rels
  const srcRelsByDoc = new Map<string, Map<string, RelEntry>>();
  for (const doc of participatingDocs) {
    const rawRels = (await doc.zip.file("word/_rels/document.xml.rels")?.async("string")) ?? null;
    srcRelsByDoc.set(doc.id, parseRelsXml(rawRels));
  }

  // Merge styles & numbering
  const mergedStyles = await mergeStyles(participatingDocs, options.styleMode, options.fontMap);
  const mergedNumbering = await mergeNumbering(
    participatingDocs,
    options.styleMode,
    mergedStyles.styleIdMaps,
  );

  // Load footnotes/endnotes/comments banks
  const notesCollector = new NotesCollector();
  for (const doc of participatingDocs) {
    await notesCollector.loadDocNotes(doc);
  }

  // Initialize relationships & media manager
  const mediaMgr = new MediaAndRelsManager(
    options.deduplicateMedia,
    options.transcodeModernImages,
  );
  const relRewriteCache = new Map<string, string>();

  // Create fresh output document.xml preserving root namespaces from baseDoc
  const baseDocXmlStr = (await baseDoc.zip.file("word/document.xml")?.async("string"))!;
  const outDocDom = parseXml(baseDocXmlStr);
  const outBody = findDescendants(outDocDom, "body", NS.W)[0];
  while (outBody.firstChild) {
    outBody.removeChild(outBody.firstChild);
  }

  let totalWords = 0;

  for (let gIdx = 0; gIdx < wordSections.length; gIdx++) {
    const group = wordSections[gIdx];
    const { doc } = group;
    const isBaseDoc = doc.id === baseDoc.id;
    const isFirstGroup = gIdx === 0;
    const isLastGroup = gIdx === wordSections.length - 1;

    const styleMap = mergedStyles.styleIdMaps.get(doc.id) ?? new Map<string, string>();
    const fallbackStyle =
      options.styleMode === "keepEach" && !isBaseDoc
        ? mergedStyles.defaultParagraphStyleMap.get(doc.id)
        : undefined;
    const numMap = mergedNumbering.numIdMaps.get(doc.id) ?? new Map<string, string>();
    const srcRels = srcRelsByDoc.get(doc.id) ?? new Map<string, RelEntry>();

    let lastAppendedNode: XmlElement | null = null;

    for (const { chunk, globalIdx } of group.items) {
      totalWords += chunk.meta.wordCount;

      for (const nodeXml of chunk.nodeXmlList) {
        const nodeDom = parseXml(nodeXml);
        const imported = outDocDom.importNode(nodeDom.documentElement!, true) as XmlElement;

        if (options.styleMode === "keepEach" && !isBaseDoc) {
          bakeThemeIntoSubtree(imported, doc.theme);
        }

        rewriteSubtreeStyleRefs(imported, outDocDom, styleMap, fallbackStyle);
        rewriteSubtreeNumIds(imported, numMap);
        prefixChunkBookmarkIds(imported, `c${globalIdx}`);

        notesCollector.processChunkSubtree(doc.id, imported, (noteEl, noteDom) => {
          if (options.styleMode === "keepEach" && !isBaseDoc) {
            bakeThemeIntoSubtree(noteEl, doc.theme);
          }
          rewriteSubtreeStyleRefs(noteEl, noteDom, styleMap);
          rewriteSubtreeNumIds(noteEl, numMap);
          applyFontMapToSubtree(noteEl, options.fontMap);
        });

        await mediaMgr.rewriteSubtreeRels(
          imported,
          doc,
          srcRels,
          mediaMgr.getDocumentRels(),
          mediaMgr.allocateDocRId,
          relRewriteCache,
        );

        outBody.appendChild(imported);
        lastAppendedNode = imported;
      }
    }

    // Prepare governing <w:sectPr> for this coalesced Word section
    const sectDom = parseXml(group.sectPrXml);
    const sectPr = outDocDom.importNode(sectDom.documentElement!, true) as XmlElement;

    // Rewrite header/footer references and copy their XML + nested rels
    await mediaMgr.rewriteSubtreeRels(
      sectPr,
      doc,
      srcRels,
      mediaMgr.getDocumentRels(),
      mediaMgr.allocateDocRId,
      relRewriteCache,
      (hfDom) => {
        if (options.styleMode === "keepEach" && !isBaseDoc) {
          bakeThemeIntoSubtree(hfDom, doc.theme);
        }
        rewriteSubtreeStyleRefs(hfDom, hfDom as unknown as XmlDocument, styleMap);
        applyFontMapToSubtree(hfDom, options.fontMap);
      },
    );

    // Header/Footer Inheritance Barrier when crossing into a new document's section
    if (options.isolateHeadersFooters && !isFirstGroup) {
      ensureHeaderFooterBarrier(outDocDom, sectPr, mediaMgr);
    }

    // Apply section break type on this section (controls how it begins after the previous section)
    if (!isFirstGroup && group.breakBefore !== "preserve") {
      setSectionBreakType(outDocDom, sectPr, group.breakBefore);
    }

    if (isLastGroup) {
      outBody.appendChild(sectPr);
    } else {
      attachSectionBreakToChunkEnd(outDocDom, outBody, lastAppendedNode, sectPr);
    }
  }

  // Post-assembly sanitization
  const docPrIdsResequenced = resequenceDocPrIds(outDocDom);
  const bookmarksRepaired = repairAndReindexBookmarks(outDocDom);
  applyFontMapToSubtree(outDocDom, options.fontMap);

  // Assemble final ZIP archive
  const outZip = new JSZip();

  const passthroughFiles = [
    "_rels/.rels",
    "docProps/core.xml",
    "docProps/app.xml",
    "word/settings.xml",
    "word/webSettings.xml",
    "word/fontTable.xml",
    "word/theme/theme1.xml",
  ];
  for (const path of passthroughFiles) {
    const file = baseDoc.zip.file(path);
    if (file) {
      outZip.file(path, await file.async("uint8array"));
    }
  }

  if (!outZip.file("_rels/.rels")) {
    outZip.file(
      "_rels/.rels",
      buildRelsXml([
        {
          id: "rId1",
          type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
          target: "word/document.xml",
        },
      ]),
    );
  }

  mediaMgr.addDocumentRel(REL_TYPES.STYLES, "styles.xml");
  if (mergedNumbering.numberingXml) {
    mediaMgr.addDocumentRel(REL_TYPES.NUMBERING, "numbering.xml");
    outZip.file("word/numbering.xml", mergedNumbering.numberingXml);
  }
  if (outZip.file("word/theme/theme1.xml")) {
    mediaMgr.addDocumentRel(REL_TYPES.THEME, "theme/theme1.xml");
  }
  if (outZip.file("word/settings.xml")) {
    mediaMgr.addDocumentRel(REL_TYPES.SETTINGS, "settings.xml");
  }
  if (outZip.file("word/webSettings.xml")) {
    mediaMgr.addDocumentRel(REL_TYPES.WEB_SETTINGS, "webSettings.xml");
  }
  if (outZip.file("word/fontTable.xml")) {
    mediaMgr.addDocumentRel(REL_TYPES.FONT_TABLE, "fontTable.xml");
  }

  const footnotesXml = notesCollector.getFootnotesXml();
  if (footnotesXml) {
    mediaMgr.addDocumentRel(REL_TYPES.FOOTNOTES, "footnotes.xml");
    outZip.file("word/footnotes.xml", footnotesXml);
  }
  const endnotesXml = notesCollector.getEndnotesXml();
  if (endnotesXml) {
    mediaMgr.addDocumentRel(REL_TYPES.ENDNOTES, "endnotes.xml");
    outZip.file("word/endnotes.xml", endnotesXml);
  }
  const commentsXml = notesCollector.getCommentsXml();
  if (commentsXml) {
    mediaMgr.addDocumentRel(REL_TYPES.COMMENTS, "comments.xml");
    outZip.file("word/comments.xml", commentsXml);
  }

  outZip.file("word/document.xml", serializeXml(outDocDom));
  outZip.file("word/styles.xml", mergedStyles.stylesXml);
  outZip.file("word/_rels/document.xml.rels", buildRelsXml(mediaMgr.getDocumentRels()));

  for (const [filePath, data] of mediaMgr.getWrittenFiles().entries()) {
    outZip.file(filePath, data);
  }

  outZip.file(
    "[Content_Types].xml",
    buildContentTypesXml(
      outZip,
      mediaMgr.getHeaderParts(),
      mediaMgr.getFooterParts(),
      mediaMgr.getExtensionsUsed(),
    ),
  );

  const bytes = await outZip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return {
    bytes,
    stats: {
      totalSections: selected.length,
      totalWords,
      mediaFilesWritten: mediaMgr.mediaFilesWritten,
      mediaDuplicatesSaved: mediaMgr.mediaDuplicatesSaved,
      imagesTranscoded: mediaMgr.imagesTranscoded,
      bookmarksRepaired,
      docPrIdsResequenced,
      footnotesMerged: notesCollector.footnotesMerged,
    },
  };
}

function ensureHeaderFooterBarrier(
  docDom: XmlDocument,
  sectPr: XmlElement,
  mediaMgr: MediaAndRelsManager,
): void {
  const hasDefaultHeader = findDescendants(sectPr, "headerReference", NS.W).some(
    (el) => (getWAttr(el, "type") ?? "default") === "default",
  );
  if (!hasDefaultHeader) {
    const hdrRef = createWElement(docDom, "headerReference");
    setWAttr(hdrRef, "type", "default");
    hdrRef.setAttributeNS(NS.R, "r:id", mediaMgr.getEmptyHeaderRId());
    if (sectPr.firstChild) {
      sectPr.insertBefore(hdrRef, sectPr.firstChild);
    } else {
      sectPr.appendChild(hdrRef);
    }
  }

  const hasDefaultFooter = findDescendants(sectPr, "footerReference", NS.W).some(
    (el) => (getWAttr(el, "type") ?? "default") === "default",
  );
  if (!hasDefaultFooter) {
    const ftrRef = createWElement(docDom, "footerReference");
    setWAttr(ftrRef, "type", "default");
    ftrRef.setAttributeNS(NS.R, "r:id", mediaMgr.getEmptyFooterRId());
    if (sectPr.firstChild) {
      sectPr.insertBefore(ftrRef, sectPr.firstChild);
    } else {
      sectPr.appendChild(ftrRef);
    }
  }
}

function setSectionBreakType(
  docDom: XmlDocument,
  sectPr: XmlElement,
  mode: "nextPage" | "continuous",
): void {
  let typeEl = findFirstChild(sectPr, "type");
  if (!typeEl) {
    typeEl = createWElement(docDom, "type");
    // Insert before pgSz / pgMar to respect ECMA-376 <w:sectPr> child order
    const anchor = findFirstChild(sectPr, "pgSz") ?? findFirstChild(sectPr, "pgMar");
    if (anchor) {
      sectPr.insertBefore(typeEl, anchor);
    } else {
      sectPr.appendChild(typeEl);
    }
  }
  setWAttr(typeEl, "val", mode);
}

function attachSectionBreakToChunkEnd(
  docDom: XmlDocument,
  body: XmlElement,
  lastNode: XmlElement | null,
  sectPr: XmlElement,
): void {
  if (lastNode && lastNode.localName === "p") {
    let pPr = findFirstChild(lastNode, "pPr");
    if (!pPr) {
      pPr = createWElement(docDom, "pPr");
      if (lastNode.firstChild) {
        lastNode.insertBefore(pPr, lastNode.firstChild);
      } else {
        lastNode.appendChild(pPr);
      }
    }
    const existing = findFirstChild(pPr, "sectPr");
    if (existing) pPr.removeChild(existing);
    pPr.appendChild(sectPr);
  } else {
    const p = createWElement(docDom, "p");
    const pPr = createWElement(docDom, "pPr");
    pPr.appendChild(sectPr);
    p.appendChild(pPr);
    body.appendChild(p);
  }
}

function buildContentTypesXml(
  zip: JSZip,
  headerParts: string[],
  footerParts: string[],
  extensionsUsed: Set<string>,
): string {
  const dom = parseXml(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${NS.CT}"/>`,
  );
  const root = dom.documentElement!;

  const allExts = new Set<string>(["rels", "xml", ...extensionsUsed]);
  for (const ext of allExts) {
    const def = dom.createElementNS(NS.CT, "Default");
    def.setAttribute("Extension", ext);
    def.setAttribute("ContentType", MIME_BY_EXT[ext] ?? "application/octet-stream");
    root.appendChild(def);
  }

  const addOverride = (partName: string, contentType: string) => {
    const ov = dom.createElementNS(NS.CT, "Override");
    ov.setAttribute("PartName", partName);
    ov.setAttribute("ContentType", contentType);
    root.appendChild(ov);
  };

  addOverride(
    "/word/document.xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  );
  addOverride(
    "/word/styles.xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
  );

  if (zip.file("word/numbering.xml")) {
    addOverride(
      "/word/numbering.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    );
  }
  if (zip.file("word/settings.xml")) {
    addOverride(
      "/word/settings.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
    );
  }
  if (zip.file("word/webSettings.xml")) {
    addOverride(
      "/word/webSettings.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml",
    );
  }
  if (zip.file("word/fontTable.xml")) {
    addOverride(
      "/word/fontTable.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
    );
  }
  if (zip.file("word/theme/theme1.xml")) {
    addOverride("/word/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
  }
  if (zip.file("word/footnotes.xml")) {
    addOverride(
      "/word/footnotes.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
    );
  }
  if (zip.file("word/endnotes.xml")) {
    addOverride(
      "/word/endnotes.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
    );
  }
  if (zip.file("word/comments.xml")) {
    addOverride(
      "/word/comments.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    );
  }
  if (zip.file("docProps/core.xml")) {
    addOverride("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  }
  if (zip.file("docProps/app.xml")) {
    addOverride(
      "/docProps/app.xml",
      "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    );
  }

  for (const hp of headerParts) {
    addOverride(hp, "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
  }
  for (const fp of footerParts) {
    addOverride(fp, "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml");
  }

  return serializeXml(dom);
}