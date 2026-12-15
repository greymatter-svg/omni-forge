export type PdfPageSizePreset = "original" | "a4" | "letter";

export type PdfFormMode = "namespace" | "flatten";

export type PdfOutlineMode = "preserve" | "preserveWithDocRoots" | "docRootsOnly" | "none";

export interface PdfOutlineNode {
  title: string;
  /** Zero-based page index inside the source PDF, or null if unresolved */
  sourcePageIndex: number | null;
  children: PdfOutlineNode[];
}

export interface PdfPageMeta {
  /** Unique ID: `${docId}::p-${pageIndex}` */
  id: string;
  docId: string;
  docName: string;
  /** Zero-based index inside the source PDF */
  pageIndex: number;
  /** Visual width in PDF points (after accounting for intrinsic rotation) */
  widthPt: number;
  /** Visual height in PDF points (after accounting for intrinsic rotation) */
  heightPt: number;
  /** Intrinsic rotation stored on the source page (0, 90, 180, 270) */
  intrinsicRotation: number;
  orientation: "portrait" | "landscape";
  sizeLabel: string; // e.g. "A4", "Letter", "Custom"
}

export interface ParsedPdfSummary {
  id: string;
  name: string;
  sizeBytes: number;
  colorTag: string;
  pageCount: number;
  outlineCount: number;
  formFieldCount: number;
  wasEncrypted: boolean;
  pages: PdfPageMeta[];
  outlines: PdfOutlineNode[];
  warnings: string[];
}

export interface SelectedPdfPageSpec {
  docId: string;
  pageIndex: number;
  /** Additional clockwise rotation chosen by user (0, 90, 180, 270) */
  extraRotation: number;
}

export interface PdfMergeOptions {
  orderedPages: SelectedPdfPageSpec[];
  pageSizePreset: PdfPageSizePreset;
  formMode: PdfFormMode;
  outlineMode: PdfOutlineMode;
  stripMetadata: boolean;
  outputFilename: string;
  clearMemoryAfterExport: boolean;
}

export interface PdfMergeStats {
  totalPages: number;
  outlinesWritten: number;
  formFieldsProcessed: number;
  pagesNormalized: number;
  pagesRotated: number;
  metadataStripped: boolean;
}