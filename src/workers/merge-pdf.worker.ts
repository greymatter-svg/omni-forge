import { parsePdfBuffer, type LoadedPdf } from "@/lib/pdf/pdf-parser";
import { mergePdfFiles } from "@/lib/pdf/pdf-merger";
import type {
  AddedPdfEntry,
  PdfWorkerRequest,
  PdfWorkerResponse,
} from "@/lib/pdf/worker-protocol";

interface WorkerGlobalBridge {
  onmessage: ((ev: MessageEvent<PdfWorkerRequest>) => void) | null;
  postMessage(message: PdfWorkerResponse, transfer?: Transferable[]): void;
}

const workerSelf = globalThis as unknown as WorkerGlobalBridge;

const loadedPdfs = new Map<string, LoadedPdf>();
let pdfSequence = 0;

function post(msg: PdfWorkerResponse, transfer?: Transferable[]): void {
  if (transfer && transfer.length > 0) {
    workerSelf.postMessage(msg, transfer);
  } else {
    workerSelf.postMessage(msg);
  }
}

workerSelf.onmessage = async (event: MessageEvent<PdfWorkerRequest>) => {
  const req = event.data;

  try {
    if (req.type === "ADD_FILES") {
      const added: AddedPdfEntry[] = [];
      const errors: string[] = [];

      for (const file of req.files) {
        try {
          post({ type: "PROGRESS", stage: "Opening " + file.name + "..." });
          const parsed = await parsePdfBuffer(file.buffer, file.name, pdfSequence++);
          loadedPdfs.set(parsed.id, parsed);
          added.push({ clientId: file.clientId, summary: parsed.summary });
        } catch (err) {
          const msg = err instanceof Error ? err.message : String(err);
          errors.push(msg);
        }
      }

      post({ type: "DOCS_ADDED", docs: added, errors });
      return;
    }

    if (req.type === "REMOVE_DOC") {
      loadedPdfs.delete(req.docId);
      post({ type: "DOC_REMOVED", docId: req.docId });
      return;
    }

    if (req.type === "CLEAR_ALL") {
      loadedPdfs.clear();
      pdfSequence = 0;
      post({ type: "CLEARED" });
      return;
    }

    if (req.type === "MERGE") {
      post({ type: "PROGRESS", stage: "Combining your PDF files..." });
      const docsArray = Array.from(loadedPdfs.values());
      const result = await mergePdfFiles(docsArray, req.options);

      const rawName = req.options.outputFilename.trim() || "merged-document.pdf";
      const filename = rawName.toLowerCase().endsWith(".pdf") ? rawName : rawName + ".pdf";
      const transferBuf = result.bytes.slice().buffer;

      let wiped = false;
      if (req.options.clearMemoryAfterExport) {
        loadedPdfs.clear();
        pdfSequence = 0;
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
    const message = err instanceof Error ? err.message : "Unexpected PDF worker error.";
    post({ type: "ERROR", message });
  }
};