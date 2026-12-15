import { PDFDocument } from "pdf-lib";
import { countOutlineNodes, extractPdfOutlines } from "./outlines";
import type { ParsedPdfSummary, PdfPageMeta } from "./types";

export interface LoadedPdf {
  id: string;
  name: string;
  sizeBytes: number;
  colorTag: string;
  bytes: Uint8Array;
  summary: ParsedPdfSummary;
}

const PDF_COLORS = ["#10b981", "#3b82f6", "#f97316", "#a855f7", "#ec4899", "#eab308"];

export async function parsePdfBuffer(
  buffer: ArrayBuffer,
  name: string,
  docIndex: number,
): Promise<LoadedPdf> {
  const bytes = new Uint8Array(buffer);
  const docId = `pdf-${docIndex + 1}-${Date.now().toString(36)}`;
  const colorTag = PDF_COLORS[docIndex % PDF_COLORS.length];
  const warnings: string[] = [];

  let pdfDoc: PDFDocument;
  try {
    pdfDoc = await PDFDocument.load(bytes, {
      ignoreEncryption: true,
      updateMetadata: false,
    });
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(`Could not read "${name}": ${detail}`);
  }

  const wasEncrypted = pdfDoc.isEncrypted;
  if (wasEncrypted) {
    warnings.push("Source PDF has encryption flags (loaded in compatibility mode).");
  }

  let formFieldCount = 0;
  try {
    formFieldCount = pdfDoc.getForm().getFields().length;
  } catch {
    formFieldCount = 0;
  }

  const outlines = extractPdfOutlines(pdfDoc);
  const outlineCount = countOutlineNodes(outlines);

  const pages: PdfPageMeta[] = pdfDoc.getPages().map((page, idx) => {
    const { width, height } = page.getSize();
    const rawAngle = page.getRotation().angle;
    const intrinsicRotation = ((rawAngle % 360) + 360) % 360;
    const swapped = intrinsicRotation === 90 || intrinsicRotation === 270;
    const widthPt = swapped ? height : width;
    const heightPt = swapped ? width : height;
    const orientation = widthPt > heightPt ? "landscape" : "portrait";

    return {
      id: `${docId}::p-${idx}`,
      docId,
      docName: name,
      pageIndex: idx,
      widthPt: Math.round(widthPt),
      heightPt: Math.round(heightPt),
      intrinsicRotation,
      orientation,
      sizeLabel: classifyPageSize(widthPt, heightPt),
    };
  });

  if (pages.length === 0) {
    throw new Error(`"${name}" contains 0 pages.`);
  }

  const summary: ParsedPdfSummary = {
    id: docId,
    name,
    sizeBytes: bytes.byteLength,
    colorTag,
    pageCount: pages.length,
    outlineCount,
    formFieldCount,
    wasEncrypted,
    pages,
    outlines,
    warnings,
  };

  return { id: docId, name, sizeBytes: bytes.byteLength, colorTag, bytes, summary };
}

export function classifyPageSize(widthPt: number, heightPt: number): string {
  const shortSide = Math.min(widthPt, heightPt);
  const longSide = Math.max(widthPt, heightPt);

  if (Math.abs(shortSide - 595.28) < 10 && Math.abs(longSide - 841.89) < 10) return "A4";
  if (Math.abs(shortSide - 612) < 10 && Math.abs(longSide - 792) < 10) return "Letter";
  if (Math.abs(shortSide - 612) < 10 && Math.abs(longSide - 1008) < 10) return "Legal";
  if (Math.abs(shortSide - 419.53) < 10 && Math.abs(longSide - 595.28) < 10) return "A5";
  if (Math.abs(shortSide - 841.89) < 10 && Math.abs(longSide - 1190.55) < 10) return "A3";
  if (Math.abs(shortSide - 540) < 12 && Math.abs(longSide - 960) < 12) return "16:9 Slide";
  return `${Math.round(widthPt)}×${Math.round(heightPt)}pt`;
}