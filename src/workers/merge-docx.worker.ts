import { parseDocxBuffer, type LoadedDocx } from "@/lib/ooxml/docx-parser";
import { mergeDocxFiles } from "@/lib/ooxml/docx-merger";
import type { ParsedDocSummary } from "@/lib/ooxml/types";
import type { WorkerRequest, WorkerResponse } from "@/lib/ooxml/worker-protocol";

interface WorkerGlobalBridge {
  onmessage: ((ev: MessageEvent<WorkerRequest>) => void) | null;
  postMessage(message: WorkerResponse, transfer?: Transferable[]): void;
}

const workerSelf = globalThis as unknown as WorkerGlobalBridge;

const loadedDocs = new Map<string, LoadedDocx>();
let docSequence = 0;

function post(msg: WorkerResponse, transfer?: Transferable[]): void {
  if (transfer && transfer.length > 0) {
    workerSelf.postMessage(msg, transfer);
  } else {
    workerSelf.postMessage(msg);
  }
}

workerSelf.onmessage = async (event: MessageEvent<WorkerRequest>) => {
  const req = event.data;

  try {
    if (req.type === "ADD_FILES") {
      const added: ParsedDocSummary[] = [];
      const errors: string[] = [];

      for (const file of req.files) {
        try {
          post({ type: "PROGRESS", stage: "Opening " + file.name + "..." });
          const parsed = await parseDocxBuffer(file.buffer, file.name, docSequence++);
          loadedDocs.set(parsed.id, parsed);
          added.push(parsed.summary);
        } catch (err) {
          const msg = err instanceof Error ? err.message : String(err);
          errors.push(msg);
        }
      }

      post({ type: "DOCS_ADDED", docs: added, errors });
      return;
    }

    if (req.type === "REMOVE_DOC") {
      loadedDocs.delete(req.docId);
      post({ type: "DOC_REMOVED", docId: req.docId });
      return;
    }

    if (req.type === "CLEAR_ALL") {
      loadedDocs.clear();
      docSequence = 0;
      post({ type: "CLEARED" });
      return;
    }

    if (req.type === "MERGE") {
      post({ type: "PROGRESS", stage: "Combining your Word documents..." });
      const docsArray = Array.from(loadedDocs.values());
      const result = await mergeDocxFiles(docsArray, req.options);

      const rawName = req.options.outputFilename.trim() || "merged-document.docx";
      const filename = rawName.toLowerCase().endsWith(".docx") ? rawName : rawName + ".docx";
      const transferBuf = result.bytes.slice().buffer;

      let wiped = false;
      if (req.options.clearMemoryAfterExport) {
        loadedDocs.clear();
        docSequence = 0;
        wiped = true;
      }

      post(
        {
          type: "MERGE_COMPLETE",
          filename,
          buffer: transferBuf,
          stats: result.stats,
          wiped,
        },
        [transferBuf],
      );
      return;
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : "Unexpected worker error.";
    post({ type: "ERROR", message });
  }
};
