import type { ParsedPdfSummary, PdfMergeOptions, PdfMergeStats } from "./types";

export interface IncomingPdfPayload {
  clientId: string;
  name: string;
  buffer: ArrayBuffer;
}

export interface AddedPdfEntry {
  clientId: string;
  summary: ParsedPdfSummary;
}

export type PdfWorkerRequest =
  | { type: "ADD_FILES"; files: IncomingPdfPayload[] }
  | { type: "REMOVE_DOC"; docId: string }
  | { type: "CLEAR_ALL" }
  | { type: "MERGE"; options: PdfMergeOptions };

export type PdfWorkerResponse =
  | { type: "DOCS_ADDED"; docs: AddedPdfEntry[]; errors: string[] }
  | { type: "DOC_REMOVED"; docId: string }
  | { type: "CLEARED" }
  | { type: "PROGRESS"; stage: string }
  | {
      type: "MERGE_COMPLETE";
      filename: string;
      buffer: ArrayBuffer;
      stats: PdfMergeStats;
      wiped: boolean;
    }
  | { type: "ERROR"; message: string };