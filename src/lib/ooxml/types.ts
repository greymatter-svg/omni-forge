export type PageOrientation = "portrait" | "landscape";

export type SectionBreakMode = "betweenDocs" | "nextPage" | "continuous" | "preserve";

export type StyleMergeMode = "keepEach" | "unifyFirst";

export interface PageGeometry {
  widthTwips: number;   // e.g., 12240 (Letter 8.5in) or 11906 (A4)
  heightTwips: number;  // e.g., 15840 (Letter 11in) or 16838 (A4)
  orientation: PageOrientation;
  label: string;        // e.g., "Letter", "A4", "Custom"
}

export interface SectionChunkMeta {
  /** Unique ID: `${docId}::sec-${index}` */
  id: string;
  docId: string;
  docName: string;
  /** Zero-based index within source document */
  sourceIndex: number;
  title: string;
  previewText: string;
  headingLevel: number | null; // 1, 2, or null for cover/unheaded block
  wordCount: number;
  paragraphCount: number;
  tableCount: number;
  imageCount: number;
  footnoteCount: number;
  hasHeader: boolean;
  hasFooter: boolean;
  geometry: PageGeometry;
}

export interface ParsedDocSummary {
  id: string;
  name: string;
  sizeBytes: number;
  colorTag: string;
  sectionCount: number;
  totalWords: number;
  fonts: string[];
  sections: SectionChunkMeta[];
  warnings: string[];
}

export interface MergeOptions {
  /** Ordered list of section IDs to include in the final .docx */
  orderedSectionIds: string[];
  styleMode: StyleMergeMode;
  breakMode: SectionBreakMode;
  isolateHeadersFooters: boolean;
  deduplicateMedia: boolean;
  transcodeModernImages: boolean;
  /** Map from source font name -> replacement font name */
  fontMap: Record<string, string>;
  outputFilename: string;
  clearMemoryAfterExport: boolean;
}

export interface MergeStats {
  totalSections: number;
  totalWords: number;
  mediaFilesWritten: number;
  mediaDuplicatesSaved: number;
  imagesTranscoded: number;
  bookmarksRepaired: number;
  docPrIdsResequenced: number;
  footnotesMerged: number;
}
