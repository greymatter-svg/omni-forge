import type { MergeOptions, MergeStats, ParsedDocSummary } from "./types";

export interface IncomingFilePayload {
  name: string;
  buffer: ArrayBuffer;
}

export type WorkerRequest =
  | { type: "ADD_FILES"; files: IncomingFilePayload[] }
  | { type: "REMOVE_DOC"; docId: string }
  | { type: "CLEAR_ALL" }
  | { type: "MERGE"; options: MergeOptions };

export type WorkerResponse =
  | { type: "DOCS_ADDED"; docs: ParsedDocSummary[]; errors: string[] }
  | { type: "DOC_REMOVED"; docId: string }
  | { type: "CLEARED" }
  | { type: "PROGRESS"; stage: string }
  | {
      type: "MERGE_COMPLETE";
      filename: string;
      buffer: ArrayBuffer;
      stats: MergeStats;
      wiped: boolean;
    }
  | { type: "ERROR"; message: string };
