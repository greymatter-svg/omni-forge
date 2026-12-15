import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRef,
  PDFString,
  PageSizes,
  degrees,
} from "pdf-lib";
import {
  remapOutlineTree,
  writePdfOutlines,
  type RemappedOutlineNode,
} from "./outlines";
import type { LoadedPdf } from "./pdf-parser";
import type { PdfMergeOptions, PdfMergeStats, PdfPageSizePreset } from "./types";

export interface PdfMergeOutput {
  bytes: Uint8Array;
  stats: PdfMergeStats;
}

const TARGET_DIMENSIONS: Record<Exclude<PdfPageSizePreset, "original">, [number, number]> = {
  a4: [PageSizes.A4[0], PageSizes.A4[1]],
  letter: [PageSizes.Letter[0], PageSizes.Letter[1]],
};

export async function mergePdfFiles(
  loadedPdfs: LoadedPdf[],
  options: PdfMergeOptions,
): Promise<PdfMergeOutput> {
  if (options.orderedPages.length === 0) {
    throw new Error("Select at least one page to merge.");
  }

  const pdfById = new Map<string, LoadedPdf>();
  for (const pdf of loadedPdfs) {
    pdfById.set(pdf.id, pdf);
  }

  // Collect participating source docs in first-appearance order
  const participatingIds: string[] = [];
  const seenIds = new Set<string>();
  for (const spec of options.orderedPages) {
    if (!pdfById.has(spec.docId)) continue;
    if (!seenIds.has(spec.docId)) {
      seenIds.add(spec.docId);
      participatingIds.push(spec.docId);
    }
  }

  if (participatingIds.length === 0) {
    throw new Error("None of the selected pages belong to loaded PDFs.");
  }

  // Load fresh mutable PDFDocument instances per participating source
  // so form flattening / field namespacing never mutates cached source bytes
  const workingDocs = new Map<string, PDFDocument>();
  let formFieldsProcessed = 0;

  for (let i = 0; i < participatingIds.length; i++) {
    const docId = participatingIds[i];
    const source = pdfById.get(docId)!;
    const doc = await PDFDocument.load(source.bytes, {
      ignoreEncryption: true,
      updateMetadata: false,
    });

    const processed = prepareSourceAcroForm(doc, `d${i + 1}_`, options.formMode);
    formFieldsProcessed += processed;
    workingDocs.set(docId, doc);
  }

  const mergedDoc = await PDFDocument.create();

  // Track mapping: docId -> (sourcePageIndex -> first mergedPageIndex)
  const docPageMaps = new Map<string, Map<number, number>>();
  const docFirstMergedPage = new Map<string, number>();

  let pagesNormalized = 0;
  let pagesRotated = 0;

  for (const spec of options.orderedPages) {
    const srcDoc = workingDocs.get(spec.docId);
    if (!srcDoc) continue;
    if (spec.pageIndex < 0 || spec.pageIndex >= srcDoc.getPageCount()) continue;

    const mergedIndex = mergedDoc.getPageCount();
    const extraRot = normalizeAngle(spec.extraRotation);
    if (extraRot !== 0) pagesRotated++;

    if (options.pageSizePreset !== "original") {
      const normalized = await appendNormalizedPage(
        mergedDoc,
        srcDoc,
        spec.pageIndex,
        options.pageSizePreset,
        extraRot,
      );
      if (normalized) {
        pagesNormalized++;
      } else {
        await appendCopiedPage(mergedDoc, srcDoc, spec.pageIndex, extraRot);
      }
    } else {
      await appendCopiedPage(mergedDoc, srcDoc, spec.pageIndex, extraRot);
    }

    if (!docFirstMergedPage.has(spec.docId)) {
      docFirstMergedPage.set(spec.docId, mergedIndex);
    }
    let pageMap = docPageMaps.get(spec.docId);
    if (!pageMap) {
      pageMap = new Map<number, number>();
      docPageMaps.set(spec.docId, pageMap);
    }
    if (!pageMap.has(spec.pageIndex)) {
      pageMap.set(spec.pageIndex, mergedIndex);
    }
  }

  // Register copied widget annotations in mergedDoc's /AcroForm so fields stay interactive
  if (options.formMode === "namespace" && formFieldsProcessed > 0) {
    registerCopiedWidgetsInAcroForm(mergedDoc);
  }

  // Reconstruct PDF Bookmark / Outline Tree
  let outlinesWritten = 0;
  if (options.outlineMode !== "none") {
    const mergedOutlines: RemappedOutlineNode[] = [];

    for (const docId of participatingIds) {
      const source = pdfById.get(docId)!;
      const pageMap = docPageMaps.get(docId);
      const firstIdx = docFirstMergedPage.get(docId);
      if (!pageMap || firstIdx === undefined) continue;

      const cleanDocLabel = source.name.replace(/\.pdf$/i, "");
      const remappedChildren = remapOutlineTree(source.summary.outlines, pageMap);

      if (options.outlineMode === "docRootsOnly") {
        mergedOutlines.push({
          title: cleanDocLabel,
          targetPageIndex: firstIdx,
          children: [],
        });
      } else if (options.outlineMode === "preserveWithDocRoots") {
        mergedOutlines.push({
          title: cleanDocLabel,
          targetPageIndex: firstIdx,
          children: remappedChildren,
        });
      } else {
        // "preserve": promote source bookmarks directly at top level
        mergedOutlines.push(...remappedChildren);
      }
    }

    outlinesWritten = writePdfOutlines(mergedDoc, mergedOutlines);
  }

  // Metadata handling & privacy scrubbing
  if (options.stripMetadata) {
    mergedDoc.setTitle("");
    mergedDoc.setAuthor("");
    mergedDoc.setSubject("");
    mergedDoc.setKeywords([]);
    mergedDoc.setProducer("");
    mergedDoc.setCreator("");
    mergedDoc.catalog.delete(PDFName.of("Metadata"));
  } else {
    const cleanTitle = options.outputFilename.replace(/\.pdf$/i, "").trim() || "Merged Document";
    mergedDoc.setTitle(cleanTitle);
    mergedDoc.setCreator("omni-forge");
    mergedDoc.setProducer("omni-forge (client-side)");
  }

  const bytes = await mergedDoc.save({ useObjectStreams: true });

  return {
    bytes,
    stats: {
      totalPages: mergedDoc.getPageCount(),
      outlinesWritten,
      formFieldsProcessed,
      pagesNormalized,
      pagesRotated,
      metadataStripped: options.stripMetadata,
    },
  };
}

function prepareSourceAcroForm(
  doc: PDFDocument,
  prefix: string,
  mode: "namespace" | "flatten",
): number {
  let count = 0;
  try {
    const form = doc.getForm();
    const fields = form.getFields();
    count = fields.length;
    if (count === 0) return 0;

    if (mode === "flatten") {
      form.flatten();
      return count;
    }

    // Namespace root AcroForm fields so merging two fillable forms never collides
    for (const field of fields) {
      const dict = field.acroField.dict;
      if (dict.get(PDFName.of("Parent"))) continue;
      const tObj = doc.context.lookup(dict.get(PDFName.of("T")));
      const existingName =
        tObj instanceof PDFString || tObj instanceof PDFHexString
          ? tObj.decodeText()
          : field.getName();
      dict.set(PDFName.of("T"), PDFHexString.fromText(prefix + existingName));
    }
  } catch {
    // Gracefully skip malformed AcroForm dictionaries
  }
  return count;
}

function registerCopiedWidgetsInAcroForm(mergedDoc: PDFDocument): void {
  const ctx = mergedDoc.context;
  const rootFieldRefs: PDFRef[] = [];
  const seenRefs = new Set<string>();

  for (const page of mergedDoc.getPages()) {
    const annots = page.node.Annots();
    if (!annots) continue;

    for (let i = 0; i < annots.size(); i++) {
      const rawRef = annots.get(i);
      if (!(rawRef instanceof PDFRef)) continue;
      const annotDict = ctx.lookupMaybe(rawRef, PDFDict);
      if (!annotDict) continue;

      const subType = annotDict.get(PDFName.of("Subtype"));
      if (!(subType instanceof PDFName) || subType !== PDFName.of("Widget")) continue;

      // Walk up /Parent chain to register the root field ref
      let currentRef: PDFRef = rawRef;
      let currentDict: PDFDict = annotDict;
      let guard = 0;
      while (guard++ < 16) {
        const parent = currentDict.get(PDFName.of("Parent"));
        if (!(parent instanceof PDFRef)) break;
        const parentDict = ctx.lookupMaybe(parent, PDFDict);
        if (!parentDict) break;
        currentRef = parent;
        currentDict = parentDict;
      }

      const key = currentRef.toString();
      if (!seenRefs.has(key)) {
        seenRefs.add(key);
        rootFieldRefs.push(currentRef);
      }
    }
  }

  if (rootFieldRefs.length === 0) return;

  const acroFormDict = mergedDoc.getForm().acroForm.dict;
  let fieldsArr = acroFormDict.lookupMaybe(PDFName.of("Fields"), PDFArray);
  if (!fieldsArr) {
    fieldsArr = PDFArray.withContext(ctx);
    acroFormDict.set(PDFName.of("Fields"), fieldsArr);
  }
  for (const ref of rootFieldRefs) {
    fieldsArr.push(ref);
  }
}

async function appendCopiedPage(
  mergedDoc: PDFDocument,
  srcDoc: PDFDocument,
  pageIndex: number,
  extraRot: number,
): Promise<void> {
  const [copied] = await mergedDoc.copyPages(srcDoc, [pageIndex]);
  if (extraRot !== 0) {
    const current = normalizeAngle(copied.getRotation().angle);
    copied.setRotation(degrees(normalizeAngle(current + extraRot)));
  }
  mergedDoc.addPage(copied);
}

async function appendNormalizedPage(
  mergedDoc: PDFDocument,
  srcDoc: PDFDocument,
  pageIndex: number,
  preset: Exclude<PdfPageSizePreset, "original">,
  extraRot: number,
): Promise<boolean> {
  const srcPage = srcDoc.getPage(pageIndex);
  const srcSize = srcPage.getSize();
  const intrinsicRot = normalizeAngle(srcPage.getRotation().angle);
  const finalRot = normalizeAngle(intrinsicRot + extraRot);

  const [baseShort, baseLong] = TARGET_DIMENSIONS[preset];
  const srcIsIntrinsicallyLandscape = srcSize.width > srcSize.height;
  const targetW = srcIsIntrinsicallyLandscape ? baseLong : baseShort;
  const targetH = srcIsIntrinsicallyLandscape ? baseShort : baseLong;

  try {
    const embedded = await mergedDoc.embedPage(srcPage);
    const scale = Math.min(targetW / embedded.width, targetH / embedded.height);
    const drawW = embedded.width * scale;
    const drawH = embedded.height * scale;
    const x = (targetW - drawW) / 2;
    const y = (targetH - drawH) / 2;

    const page = mergedDoc.addPage([targetW, targetH]);
    page.drawPage(embedded, { x, y, width: drawW, height: drawH });
    if (finalRot !== 0) {
      page.setRotation(degrees(finalRot));
    }
    return true;
  } catch {
    // Blank/empty pages cannot be embedded via embedPage; fall back cleanly to copyPages
    return false;
  }
}

function normalizeAngle(angle: number): number {
  return ((Math.round(angle) % 360) + 360) % 360;
}