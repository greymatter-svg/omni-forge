"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Bookmark,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  FileText,
  GripVertical,
  Layers,
  Loader2,
  RotateCcw,
  RotateCw,
  ShieldCheck,
  SlidersHorizontal,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import type {
  ParsedPdfSummary,
  PdfFormMode,
  PdfMergeStats,
  PdfOutlineMode,
  PdfOutlineNode,
  PdfPageMeta,
  PdfPageSizePreset,
} from "@/lib/pdf/types";
import type {
  IncomingPdfPayload,
  PdfWorkerRequest,
  PdfWorkerResponse,
} from "@/lib/pdf/worker-protocol";
import { renderPdfThumbnails } from "@/lib/pdf/thumbnail-renderer";

interface QueuePageItem extends PdfPageMeta {
  docColor: string;
  included: boolean;
  extraRotation: number;
}

type BufferMap = Map<string, Uint8Array>;
type AbortMap = Map<string, AbortController>;

function formatBytes(bytes: number): string {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / (1024 * 1024)).toFixed(2) + " MB";
}

function triggerPdfDownload(buffer: ArrayBuffer, filename: string): void {
  const blob = new Blob([buffer], { type: "application/pdf" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}

function OutlineTreeList({
  nodes,
  activePageIndices,
  depth = 0,
}: {
  nodes: PdfOutlineNode[];
  activePageIndices: Set<number>;
  depth?: number;
}) {
  return (
    <ul className={depth === 0 ? "space-y-1" : "mt-1 space-y-1 border-l border-zinc-800 pl-3"}>
      {nodes.map((node, idx) => {
        const included =
          node.sourcePageIndex !== null && activePageIndices.has(node.sourcePageIndex);
        return (
          <li key={`${depth}-${idx}-${node.title}`}>
            <div className="flex items-center justify-between gap-2 rounded-md px-2 py-1 text-xs hover:bg-zinc-900/80">
              <span
                className={
                  included ? "truncate text-zinc-200" : "truncate text-zinc-500 line-through"
                }
              >
                {node.title}
              </span>
              {node.sourcePageIndex !== null && (
                <span className="shrink-0 font-mono text-[10px] text-zinc-500">
                  Page {node.sourcePageIndex + 1}
                </span>
              )}
            </div>
            {node.children.length > 0 && (
              <OutlineTreeList
                nodes={node.children}
                activePageIndices={activePageIndices}
                depth={depth + 1}
              />
            )}
          </li>
        );
      })}
    </ul>
  );
}

export default function PdfForgeWorkspace() {
  const workerRef = useRef<Worker | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const pendingBuffersRef = useRef<BufferMap | null>(null);
  const thumbAbortControllersRef = useRef<AbortMap | null>(null);

  const [docs, setDocs] = useState<ParsedPdfSummary[]>([]);
  const [queue, setQueue] = useState<QueuePageItem[]>([]);
  const [thumbnails, setThumbnails] = useState<Record<string, string>>({});
  const [activeTab, setActiveTab] = useState<"pages" | "outlines">("pages");
  const [showExcluded, setShowExcluded] = useState(true);

  const [draggedId, setDraggedId] = useState<string | null>(null);
  const [dragOverId, setDragOverId] = useState<string | null>(null);
  const [isDraggingFile, setIsDraggingFile] = useState(false);

  const [busyStage, setBusyStage] = useState<string | null>(null);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);
  const [lastExport, setLastExport] = useState<{ filename: string; stats: PdfMergeStats } | null>(
    null,
  );

  // Merge options
  const [outputFilename, setOutputFilename] = useState("merged-document.pdf");
  const [pageSizePreset, setPageSizePreset] = useState<PdfPageSizePreset>("original");
  const [outlineMode, setOutlineMode] = useState<PdfOutlineMode>("preserveWithDocRoots");
  const [formMode, setFormMode] = useState<PdfFormMode>("namespace");

  useEffect(() => {
    const worker = new Worker(
      new URL("../../workers/merge-pdf.worker.ts", import.meta.url),
      { type: "module" },
    );
    workerRef.current = worker;

    const pendingBuffers = (pendingBuffersRef.current ??= new Map());
    const abortControllers = (thumbAbortControllersRef.current ??= new Map());

    worker.onmessage = (event: MessageEvent<PdfWorkerResponse>) => {
      const msg = event.data;

      if (msg.type === "PROGRESS") {
        setBusyStage(msg.stage);
        return;
      }

      if (msg.type === "DOCS_ADDED") {
        setBusyStage(null);
        if (msg.errors.length > 0) {
          setErrorBanner(msg.errors.join(" "));
        }
        if (msg.docs.length > 0) {
          const summaries = msg.docs.map((entry) => entry.summary);
          setDocs((prev) => [...prev, ...summaries]);

          const newPages: QueuePageItem[] = summaries.flatMap((doc) =>
            doc.pages.map((page) => ({
              ...page,
              docColor: doc.colorTag,
              included: true,
              extraRotation: 0,
            })),
          );
          setQueue((prev) => [...prev, ...newPages]);

          for (const entry of msg.docs) {
            const bytes = pendingBuffers.get(entry.clientId);
            pendingBuffers.delete(entry.clientId);
            if (!bytes) continue;

            const controller = new AbortController();
            abortControllers.set(entry.summary.id, controller);

            void renderPdfThumbnails(
              entry.summary.id,
              bytes,
              (pageId, dataUrl) => {
                setThumbnails((prev) => ({ ...prev, [pageId]: dataUrl }));
              },
              controller.signal,
            )
              .catch(() => {
                // Non-fatal fallback
              })
              .finally(() => {
                abortControllers.delete(entry.summary.id);
              });
          }
        }
        return;
      }

      if (msg.type === "DOC_REMOVED") {
        abortControllers.get(msg.docId)?.abort();
        abortControllers.delete(msg.docId);
        setDocs((prev) => prev.filter((d) => d.id !== msg.docId));
        setQueue((prev) => prev.filter((item) => item.docId !== msg.docId));
        setThumbnails((prev) => {
          const next = { ...prev };
          for (const key of Object.keys(next)) {
            if (key.startsWith(msg.docId + "::")) delete next[key];
          }
          return next;
        });
        return;
      }

      if (msg.type === "CLEARED") {
        for (const c of abortControllers.values()) c.abort();
        abortControllers.clear();
        pendingBuffers.clear();
        setDocs([]);
        setQueue([]);
        setThumbnails({});
        setBusyStage(null);
        return;
      }

      if (msg.type === "MERGE_COMPLETE") {
        setBusyStage(null);
        triggerPdfDownload(msg.buffer, msg.filename);
        setLastExport({ filename: msg.filename, stats: msg.stats });
        if (msg.wiped) {
          for (const c of abortControllers.values()) c.abort();
          abortControllers.clear();
          setDocs([]);
          setQueue([]);
          setThumbnails({});
        }
        return;
      }

      if (msg.type === "ERROR") {
        setBusyStage(null);
        setErrorBanner(msg.message);
      }
    };

    return () => {
      for (const c of abortControllers.values()) c.abort();
      abortControllers.clear();
      pendingBuffers.clear();
      worker.terminate();
      workerRef.current = null;
    };
  }, []);

  const includedPages = useMemo(() => queue.filter((p) => p.included), [queue]);
  const visibleQueue = useMemo(
    () => (showExcluded ? queue : includedPages),
    [showExcluded, queue, includedPages],
  );

  const totalOutlines = useMemo(
    () => docs.reduce((sum, d) => sum + d.outlineCount, 0),
    [docs],
  );

  const totalFormFields = useMemo(
    () => docs.reduce((sum, d) => sum + d.formFieldCount, 0),
    [docs],
  );

  const sendToWorker = (req: PdfWorkerRequest, transfer?: Transferable[]) => {
    if (!workerRef.current) return;
    if (transfer && transfer.length > 0) {
      workerRef.current.postMessage(req, transfer);
    } else {
      workerRef.current.postMessage(req);
    }
  };

  const handleFiles = async (fileList: FileList | File[]) => {
    const files = Array.from(fileList);
    if (files.length === 0) return;

    const valid = files.filter((f) => f.name.toLowerCase().endsWith(".pdf"));
    if (valid.length === 0) {
      setErrorBanner("Please pick one or more PDF (.pdf) files.");
      return;
    }

    setErrorBanner(null);
    setBusyStage("Opening " + valid.length + " PDF file(s)...");

    const payloads: IncomingPdfPayload[] = [];
    const transfers: Transferable[] = [];
    const pendingMap = (pendingBuffersRef.current ??= new Map());

    for (let i = 0; i < valid.length; i++) {
      const file = valid[i];
      const buffer = await file.arrayBuffer();
      const clientId = `${Date.now().toString(36)}-${i}-${Math.random().toString(36).slice(2, 7)}`;

      pendingMap.set(clientId, new Uint8Array(buffer.slice(0)));
      payloads.push({ clientId, name: file.name, buffer });
      transfers.push(buffer);
    }

    sendToWorker({ type: "ADD_FILES", files: payloads }, transfers);
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      void handleFiles(e.target.files);
      e.target.value = "";
    }
  };

  const handleFileDropZone = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDraggingFile(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      void handleFiles(e.dataTransfer.files);
    }
  };

  const togglePage = (id: string) => {
    setQueue((prev) =>
      prev.map((item) => (item.id === id ? { ...item, included: !item.included } : item)),
    );
  };

  const rotatePage = (id: string, deltaDeg: number) => {
    setQueue((prev) =>
      prev.map((item) =>
        item.id === id
          ? { ...item, extraRotation: (item.extraRotation + deltaDeg + 360) % 360 }
          : item,
      ),
    );
  };

  const setAllIncluded = (included: boolean) => {
    setQueue((prev) => prev.map((item) => ({ ...item, included })));
  };

  const setDocIncluded = (docId: string, included: boolean) => {
    setQueue((prev) =>
      prev.map((item) => (item.docId === docId ? { ...item, included } : item)),
    );
  };

  const movePage = (id: string, delta: -1 | 1) => {
    setQueue((prev) => {
      const idx = prev.findIndex((item) => item.id === id);
      if (idx === -1) return prev;
      const nextIdx = idx + delta;
      if (nextIdx < 0 || nextIdx >= prev.length) return prev;
      const copy = [...prev];
      const [moved] = copy.splice(idx, 1);
      copy.splice(nextIdx, 0, moved);
      return copy;
    });
  };

  const handleCardDrop = (targetId: string) => {
    if (!draggedId || draggedId === targetId) {
      setDraggedId(null);
      setDragOverId(null);
      return;
    }
    setQueue((prev) => {
      const fromIdx = prev.findIndex((item) => item.id === draggedId);
      const toIdx = prev.findIndex((item) => item.id === targetId);
      if (fromIdx === -1 || toIdx === -1) return prev;
      const copy = [...prev];
      const [moved] = copy.splice(fromIdx, 1);
      copy.splice(toIdx, 0, moved);
      return copy;
    });
    setDraggedId(null);
    setDragOverId(null);
  };

  const resetQueueOrder = () => {
    const docOrder = new Map<string, number>();
    docs.forEach((d, idx) => docOrder.set(d.id, idx));
    setQueue((prev) =>
      [...prev]
        .map((p) => ({ ...p, extraRotation: 0 }))
        .sort((a, b) => {
          const da = docOrder.get(a.docId) ?? 0;
          const db = docOrder.get(b.docId) ?? 0;
          if (da !== db) return da - db;
          return a.pageIndex - b.pageIndex;
        }),
    );
  };

  const handleMerge = () => {
    if (includedPages.length === 0) {
      setErrorBanner("Select at least one page to combine.");
      return;
    }
    setErrorBanner(null);
    setBusyStage("Combining your PDF files...");
    sendToWorker({
      type: "MERGE",
      options: {
        orderedPages: includedPages.map((p) => ({
          docId: p.docId,
          pageIndex: p.pageIndex,
          extraRotation: p.extraRotation,
        })),
        pageSizePreset,
        formMode,
        outlineMode,
        stripMetadata: true,
        outputFilename,
        clearMemoryAfterExport: true,
      },
    });
  };

  return (
    <div className="flex h-[calc(100vh-3rem)] flex-col overflow-hidden bg-zinc-950 text-zinc-100">
      {/* Top Bar */}
      <header className="flex h-12 shrink-0 items-center justify-between border-b border-zinc-800/80 bg-zinc-950/90 px-5">
        <div className="flex items-center gap-2.5">
          <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-emerald-500/15 text-emerald-400 ring-1 ring-emerald-500/30">
            <FileText className="h-3.5 w-3.5" />
          </div>
          <h1 className="text-sm font-semibold tracking-tight text-zinc-50">PDF Merger</h1>
          <span className="rounded-full bg-zinc-900 px-2 py-0.5 font-mono text-[10px] font-medium text-zinc-400 ring-1 ring-zinc-800">
            .pdf
          </span>
        </div>

        <div className="flex items-center gap-4 text-xs text-zinc-400">
          <div className="hidden items-center gap-1.5 rounded-full bg-emerald-500/10 px-2.5 py-0.5 text-emerald-400 ring-1 ring-emerald-500/20 md:flex">
            <ShieldCheck className="h-3.5 w-3.5" />
            <span>Runs locally on your device</span>
          </div>
          {docs.length > 0 && (
            <div className="flex items-center gap-3 font-mono text-[11px] text-zinc-400">
              <span>{docs.length} {docs.length === 1 ? "file" : "files"}</span>
              <span className="text-zinc-700">|</span>
              <span>{includedPages.length} pages</span>
              <span className="text-zinc-700">|</span>
              <span>{totalOutlines} bookmarks</span>
            </div>
          )}
        </div>
      </header>

      {docs.length === 0 ? (
        <div
          className="relative flex flex-1 flex-col items-center justify-center overflow-y-auto bg-[#0f0f10] px-6 py-12"
          style={{
            backgroundImage:
              "radial-gradient(rgba(255,255,255,0.06) 1px, transparent 1px)",
            backgroundSize: "24px 24px",
          }}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".pdf,application/pdf"
            multiple
            onChange={handleFileInputChange}
            className="hidden"
          />

          {lastExport && (
            <div className="mb-6 flex w-full max-w-xl items-center justify-between gap-3 rounded-xl border border-emerald-500/25 bg-[#161a18] px-4 py-3 text-sm text-zinc-200 shadow-lg">
              <div className="flex min-w-0 items-center gap-2.5">
                <div className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full bg-emerald-500/15 text-emerald-400">
                  <Check className="h-3.5 w-3.5" />
                </div>
                <div className="min-w-0">
                  <p className="truncate font-medium">Saved {lastExport.filename}</p>
                  <p className="text-xs text-zinc-400">
                    {lastExport.stats.totalPages}{" "}
                    {lastExport.stats.totalPages === 1 ? "page" : "pages"} · Original files cleared
                    for privacy
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setLastExport(null)}
                className="rounded-lg p-1 text-zinc-500 hover:bg-white/5 hover:text-zinc-200"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          )}

          {errorBanner && (
            <div className="mb-6 flex w-full max-w-xl items-start justify-between gap-2.5 rounded-xl border border-rose-500/30 bg-rose-950/30 px-4 py-3 text-sm text-rose-200">
              <div className="flex items-start gap-2.5">
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-400" />
                <p>{errorBanner}</p>
              </div>
              <button
                type="button"
                onClick={() => setErrorBanner(null)}
                className="rounded-lg p-1 text-rose-300/70 hover:bg-white/5 hover:text-rose-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          )}

          <div className="w-full max-w-xl text-center">
            <h2 className="text-2xl font-semibold tracking-tight text-zinc-100 sm:text-3xl">
              Combine PDF files without losing bookmarks or forms
            </h2>
            <p className="mt-2.5 text-sm text-zinc-400">
              Merge .pdf files right in your browser, preview and reorder pages, and rotate
              individual sheets. Your files are never uploaded.
            </p>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDraggingFile(true);
              }}
              onDragLeave={() => setIsDraggingFile(false)}
              onDrop={handleFileDropZone}
              onClick={() => fileInputRef.current?.click()}
              className={`mt-8 cursor-pointer rounded-2xl border p-10 transition-all ${
                isDraggingFile
                  ? "scale-[1.01] border-emerald-500 bg-emerald-500/[0.06]"
                  : "border-white/[0.09] bg-[#161618] shadow-2xl shadow-black/40 hover:border-white/[0.16] hover:bg-[#19191c]"
              }`}
            >
              <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl bg-emerald-500/15 text-emerald-400 ring-1 ring-emerald-500/25">
                <Upload className="h-5 w-5" />
              </div>

              <p className="mt-4 text-sm font-medium text-zinc-100">
                {busyStage ?? "Drop PDF files here"}
              </p>
              <p className="mt-1 text-xs text-zinc-500">
                or click to pick one or more .pdf files from your computer
              </p>

              <span className="mt-5 inline-flex items-center rounded-lg bg-emerald-500 px-4 py-2 text-xs font-medium text-zinc-950 shadow-sm transition hover:bg-emerald-400">
                Choose PDF files
              </span>
            </div>

            <div className="mt-6 flex flex-wrap items-center justify-center gap-x-6 gap-y-2 text-xs text-zinc-500">
              <span>Keeps clickable bookmarks</span>
              <span className="text-zinc-700">•</span>
              <span>Editable or locked fillable forms</span>
              <span className="text-zinc-700">•</span>
              <span>Rotate &amp; resize to A4 or Letter</span>
            </div>
          </div>
        </div>
      ) : (
        <>
      {/* Error Banner */}
      {errorBanner && (
        <div className="flex items-center justify-between border-b border-red-500/30 bg-red-950/50 px-5 py-2 text-xs text-red-200">
          <div className="flex items-center gap-2">
            <AlertTriangle className="h-4 w-4 shrink-0 text-red-400" />
            <span>{errorBanner}</span>
          </div>
          <button
            type="button"
            onClick={() => setErrorBanner(null)}
            className="rounded p-1 hover:bg-red-900/50"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Main 3-Pane Workspace */}
      <div className="flex min-h-0 flex-1 overflow-hidden">
        {/* LEFT PANE: Your PDF Files */}
        <aside className="flex w-80 shrink-0 flex-col border-r border-zinc-800/80 bg-zinc-950">
          <div className="flex items-center justify-between border-b border-zinc-800/80 px-4 py-3">
            <span className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
              Your PDF Files
            </span>
            {docs.length > 0 && (
              <button
                type="button"
                onClick={() => sendToWorker({ type: "CLEAR_ALL" })}
                className="flex items-center gap-1 text-[11px] text-zinc-400 transition hover:text-red-400"
              >
                <Trash2 className="h-3 w-3" />
                Clear all
              </button>
            )}
          </div>

          <div className="p-3">
            <input
              ref={fileInputRef}
              type="file"
              accept=".pdf,application/pdf"
              multiple
              onChange={handleFileInputChange}
              className="hidden"
            />
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDraggingFile(true);
              }}
              onDragLeave={() => setIsDraggingFile(false)}
              onDrop={handleFileDropZone}
              onClick={() => fileInputRef.current?.click()}
              className={
                "flex cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed px-4 py-6 text-center transition " +
                (isDraggingFile
                  ? "border-emerald-500 bg-emerald-500/10"
                  : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700 hover:bg-zinc-900/70")
              }
            >
              <Upload className="mb-2 h-5 w-5 text-emerald-400" />
              <p className="text-xs font-medium text-zinc-200">Drop PDF files here or browse</p>
              <p className="mt-1 text-[11px] text-zinc-500">
                Shows page previews and keeps bookmarks working
              </p>
            </div>
          </div>

          <div className="flex-1 space-y-2 overflow-y-auto px-3 pb-4">
            {docs.length === 0 ? (
              <div className="rounded-lg border border-zinc-900 bg-zinc-900/30 p-4 text-center text-xs text-zinc-500">
                Add two or more PDFs to rearrange or rotate pages, keep bookmarks intact, and
                combine them into one file.
              </div>
            ) : (
              docs.map((doc) => {
                const docSelectedCount = queue.filter(
                  (q) => q.docId === doc.id && q.included,
                ).length;
                const allSelected = docSelectedCount === doc.pageCount;

                return (
                  <div
                    key={doc.id}
                    className="group relative overflow-hidden rounded-lg border border-zinc-800/90 bg-zinc-900/50 p-3"
                  >
                    <div
                      className="absolute inset-y-0 left-0 w-1"
                      style={{ backgroundColor: doc.colorTag }}
                    />
                    <div className="flex items-start justify-between gap-2 pl-2">
                      <div className="min-w-0">
                        <p className="truncate text-xs font-medium text-zinc-100" title={doc.name}>
                          {doc.name}
                        </p>
                        <p className="mt-0.5 font-mono text-[10px] text-zinc-500">
                          {formatBytes(doc.sizeBytes)} · {doc.pageCount}{" "}
                          {doc.pageCount === 1 ? "page" : "pages"}
                          {doc.outlineCount > 0 ? ` · ${doc.outlineCount} bookmarks` : ""}
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => sendToWorker({ type: "REMOVE_DOC", docId: doc.id })}
                        className="rounded p-1 text-zinc-500 transition hover:bg-zinc-800 hover:text-red-400"
                        title="Remove file"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>

                    <div className="mt-2.5 flex items-center justify-between pl-2">
                      <span className="text-[10px] text-zinc-400">
                        {docSelectedCount} of {doc.pageCount} selected
                      </span>
                      <button
                        type="button"
                        onClick={() => setDocIncluded(doc.id, !allSelected)}
                        className="text-[10px] font-medium text-emerald-400 hover:text-emerald-300"
                      >
                        {allSelected ? "Uncheck all" : "Select all"}
                      </button>
                    </div>

                    {doc.warnings.length > 0 && (
                      <div className="mt-2 ml-2 rounded bg-amber-500/10 px-2 py-1 text-[10px] text-amber-300">
                        This PDF has password restrictions — opened in compatibility mode.
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </aside>

        {/* CENTER PANE: Pages & Bookmarks */}
        <main className="flex min-w-0 flex-1 flex-col bg-zinc-950/60">
          <div className="flex items-center justify-between border-b border-zinc-800/80 px-5 py-2.5">
            <div className="flex items-center gap-1 rounded-lg bg-zinc-900 p-1 ring-1 ring-zinc-800">
              <button
                type="button"
                onClick={() => setActiveTab("pages")}
                className={
                  "flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition " +
                  (activeTab === "pages"
                    ? "bg-zinc-800 text-zinc-100 shadow-sm"
                    : "text-zinc-400 hover:text-zinc-200")
                }
              >
                <Layers className="h-3.5 w-3.5" />
                Pages ({queue.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveTab("outlines")}
                className={
                  "flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition " +
                  (activeTab === "outlines"
                    ? "bg-zinc-800 text-zinc-100 shadow-sm"
                    : "text-zinc-400 hover:text-zinc-200")
                }
              >
                <Bookmark className="h-3.5 w-3.5" />
                Bookmarks ({totalOutlines})
              </button>
            </div>

            {activeTab === "pages" && queue.length > 0 && (
              <div className="flex items-center gap-2 text-[11px]">
                <button
                  type="button"
                  onClick={() => setAllIncluded(true)}
                  className="rounded-md border border-zinc-800 bg-zinc-900 px-2.5 py-1 text-zinc-300 hover:bg-zinc-800"
                >
                  Select all
                </button>
                <button
                  type="button"
                  onClick={() => setAllIncluded(false)}
                  className="rounded-md border border-zinc-800 bg-zinc-900 px-2.5 py-1 text-zinc-300 hover:bg-zinc-800"
                >
                  Unselect all
                </button>
                <button
                  type="button"
                  onClick={resetQueueOrder}
                  className="flex items-center gap-1 rounded-md border border-zinc-800 bg-zinc-900 px-2.5 py-1 text-zinc-300 hover:bg-zinc-800"
                  title="Put pages back in their original order and undo rotations"
                >
                  <RotateCcw className="h-3 w-3" />
                  Reset
                </button>
                <label className="ml-1 flex cursor-pointer items-center gap-1.5 text-zinc-400">
                  <input
                    type="checkbox"
                    checked={showExcluded}
                    onChange={(e) => setShowExcluded(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-zinc-700 bg-zinc-900 accent-emerald-500"
                  />
                  Show unchecked
                </label>
              </div>
            )}
          </div>

          <div className="flex-1 overflow-y-auto p-5">
            {activeTab === "pages" ? (
              queue.length === 0 ? (
                <div className="flex h-full flex-col items-center justify-center text-center">
                  <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-zinc-900 text-zinc-500 ring-1 ring-zinc-800">
                    <FileText className="h-6 w-6" />
                  </div>
                  <h2 className="text-sm font-medium text-zinc-200">No PDF files added yet</h2>
                  <p className="mt-1 max-w-md text-xs text-zinc-500">
                    Add your PDF files on the left. Drag pages to change their order, rotate
                    sideways scans, and uncheck any pages you want to skip.
                  </p>
                </div>
              ) : (
                <div className="grid grid-cols-2 gap-4 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5">
                  {visibleQueue.map((item) => {
                    const exportIndex = includedPages.findIndex((p) => p.id === item.id);
                    const fullIdx = queue.findIndex((q) => q.id === item.id);
                    const isOver = dragOverId === item.id && draggedId !== item.id;
                    const thumbUrl = thumbnails[item.id];

                    return (
                      <div
                        key={item.id}
                        draggable
                        onDragStart={() => setDraggedId(item.id)}
                        onDragOver={(e) => {
                          e.preventDefault();
                          setDragOverId(item.id);
                        }}
                        onDragLeave={() => setDragOverId(null)}
                        onDrop={() => handleCardDrop(item.id)}
                        onDragEnd={() => {
                          setDraggedId(null);
                          setDragOverId(null);
                        }}
                        className={
                          "group relative flex flex-col overflow-hidden rounded-xl border transition " +
                          (isOver
                            ? "border-emerald-500 bg-emerald-500/10"
                            : item.included
                              ? "border-zinc-800/90 bg-zinc-900/60 hover:border-zinc-700"
                              : "border-zinc-900 bg-zinc-950/70 opacity-50")
                        }
                      >
                        <div className="h-1 w-full" style={{ backgroundColor: item.docColor }} />

                        <div className="flex items-center justify-between px-2.5 pt-2">
                          <div className="flex items-center gap-1.5">
                            <GripVertical className="h-3.5 w-3.5 cursor-grab text-zinc-600 group-hover:text-zinc-400" />
                            <button
                              type="button"
                              onClick={() => togglePage(item.id)}
                              className={
                                "flex h-4 w-4 items-center justify-center rounded border transition " +
                                (item.included
                                  ? "border-emerald-500 bg-emerald-500 text-zinc-950"
                                  : "border-zinc-700 bg-zinc-900 text-transparent hover:border-zinc-500")
                              }
                              title={item.included ? "Skip this page" : "Include this page"}
                            >
                              <Check className="h-3 w-3 stroke-[3]" />
                            </button>
                            {item.included && (
                              <span className="rounded bg-zinc-800 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-zinc-200">
                                #{exportIndex + 1}
                              </span>
                            )}
                          </div>

                          <div className="flex items-center gap-0.5">
                            <button
                              type="button"
                              onClick={() => rotatePage(item.id, 90)}
                              className="rounded p-1 text-zinc-400 transition hover:bg-zinc-800 hover:text-emerald-300"
                              title="Rotate page"
                            >
                              <RotateCw className="h-3 w-3" />
                            </button>
                            <button
                              type="button"
                              disabled={fullIdx <= 0}
                              onClick={() => movePage(item.id, -1)}
                              className="rounded p-1 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200 disabled:opacity-25"
                              title="Move left"
                            >
                              <ChevronLeft className="h-3 w-3" />
                            </button>
                            <button
                              type="button"
                              disabled={fullIdx >= queue.length - 1}
                              onClick={() => movePage(item.id, 1)}
                              className="rounded p-1 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200 disabled:opacity-25"
                              title="Move right"
                            >
                              <ChevronRight className="h-3 w-3" />
                            </button>
                          </div>
                        </div>

                        <div
                          onClick={() => togglePage(item.id)}
                          className="relative mx-2.5 my-2 flex aspect-[3/4] cursor-pointer items-center justify-center overflow-hidden rounded-lg bg-zinc-950/90 ring-1 ring-zinc-800/80"
                        >
                          {thumbUrl ? (
                            <>
                              {/* eslint-disable-next-line @next/next/no-img-element */}
                              <img
                                src={thumbUrl}
                                alt={`${item.docName} page ${item.pageIndex + 1}`}
                                draggable={false}
                                className="max-h-full max-w-full object-contain transition-transform duration-200"
                                style={{
                                  transform: `rotate(${item.extraRotation}deg)`,
                                }}
                              />
                            </>
                          ) : (
                            <div className="flex flex-col items-center gap-1 text-[10px] text-zinc-600">
                              <Loader2 className="h-4 w-4 animate-spin" />
                              <span>Loading preview...</span>
                            </div>
                          )}

                          {item.extraRotation !== 0 && (
                            <span className="absolute right-1.5 bottom-1.5 rounded bg-zinc-950/90 px-1.5 py-0.5 font-mono text-[9px] font-semibold text-emerald-300 ring-1 ring-emerald-500/40">
                              +{item.extraRotation}°
                            </span>
                          )}
                        </div>

                        <div className="px-2.5 pb-2.5">
                          <p
                            className="truncate text-[11px] font-medium text-zinc-200"
                            title={item.docName}
                          >
                            {item.docName}
                          </p>
                          <div className="mt-1 flex items-center justify-between font-mono text-[10px] text-zinc-500">
                            <span>Page {item.pageIndex + 1}</span>
                            <span
                              className={
                                item.orientation === "landscape"
                                  ? "text-blue-400"
                                  : "text-zinc-400"
                              }
                            >
                              {item.sizeLabel} ·{" "}
                              {item.orientation === "landscape" ? "Landscape" : "Portrait"}
                            </span>
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )
            ) : (
              /* Bookmarks Preview Tab */
              <div className="mx-auto max-w-2xl space-y-4">
                <div>
                  <h2 className="text-sm font-semibold text-zinc-100">
                    Table of Contents Preview
                  </h2>
                  <p className="text-xs text-zinc-500">
                    Bookmarks automatically update to match your new page order. Crossed-out items
                    point to unchecked pages and will be skipped.
                  </p>
                </div>

                {docs.length === 0 ? (
                  <div className="rounded-xl border border-zinc-900 bg-zinc-900/30 p-8 text-center text-xs text-zinc-500">
                    Add PDF files to see their bookmarks here.
                  </div>
                ) : (
                  docs.map((doc) => {
                    const activeIndices = new Set(
                      includedPages.filter((p) => p.docId === doc.id).map((p) => p.pageIndex),
                    );
                    return (
                      <div
                        key={doc.id}
                        className="rounded-xl border border-zinc-800/80 bg-zinc-900/40 p-4"
                      >
                        <div className="mb-2 flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span
                              className="h-2 w-2 rounded-full"
                              style={{ backgroundColor: doc.colorTag }}
                            />
                            <h3 className="text-xs font-semibold text-zinc-100">{doc.name}</h3>
                          </div>
                          <span className="font-mono text-[10px] text-zinc-500">
                            {doc.outlineCount} bookmarks
                          </span>
                        </div>
                        {doc.outlines.length === 0 ? (
                          <p className="text-[11px] text-zinc-500">
                            This PDF has no saved bookmarks (we can still add a bookmark for the
                            file name on the right).
                          </p>
                        ) : (
                          <OutlineTreeList
                            nodes={doc.outlines}
                            activePageIndices={activeIndices}
                          />
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            )}
          </div>
        </main>

        {/* RIGHT PANE: Merge Options */}
        <aside className="flex w-80 shrink-0 flex-col border-l border-zinc-800/80 bg-zinc-950">
          <div className="flex items-center gap-2 border-b border-zinc-800/80 px-4 py-3">
            <SlidersHorizontal className="h-3.5 w-3.5 text-zinc-400" />
            <span className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
              Merge Options
            </span>
          </div>

          <div className="flex-1 space-y-5 overflow-y-auto p-4">
            {/* Save As */}
            <div>
              <label className="mb-1.5 block text-xs font-medium text-zinc-300">Save As</label>
              <input
                type="text"
                value={outputFilename}
                onChange={(e) => setOutputFilename(e.target.value)}
                placeholder="merged-document.pdf"
                className="w-full rounded-lg border border-zinc-800 bg-zinc-900 px-3 py-2 font-mono text-xs text-zinc-100 outline-none focus:border-emerald-500"
              />
            </div>

            {/* Page Size */}
            <div>
              <label className="mb-1.5 block text-xs font-medium text-zinc-300">Page Size</label>
              <select
                value={pageSizePreset}
                onChange={(e) => setPageSizePreset(e.target.value as PdfPageSizePreset)}
                className="w-full rounded-lg border border-zinc-800 bg-zinc-900 px-3 py-2 text-xs text-zinc-100 outline-none focus:border-emerald-500"
              >
                <option value="original">Keep original page sizes</option>
                <option value="a4">Match all to A4 (keeps sideways pages)</option>
                <option value="letter">Match all to US Letter (keeps sideways pages)</option>
              </select>
            </div>

            {/* Bookmarks */}
            <div>
              <label className="mb-1.5 block text-xs font-medium text-zinc-300">
                Table of Contents / Bookmarks
              </label>
              <select
                value={outlineMode}
                onChange={(e) => setOutlineMode(e.target.value as PdfOutlineMode)}
                className="w-full rounded-lg border border-zinc-800 bg-zinc-900 px-3 py-2 text-xs text-zinc-100 outline-none focus:border-emerald-500"
              >
                <option value="preserveWithDocRoots">Group by file name + keep bookmarks</option>
                <option value="preserve">Keep existing bookmarks as-is</option>
                <option value="docRootsOnly">Add one bookmark per file only</option>
                <option value="none">Do not include bookmarks</option>
              </select>
            </div>

            {/* Fillable Forms */}
            <div>
              <label className="mb-1.5 flex items-center justify-between text-xs font-medium text-zinc-300">
                <span>Fillable Forms</span>
                {totalFormFields > 0 && (
                  <span className="rounded bg-emerald-500/15 px-1.5 py-0.5 font-mono text-[10px] text-emerald-300">
                    {totalFormFields} fields
                  </span>
                )}
              </label>
              <div className="space-y-1.5">
                <button
                  type="button"
                  onClick={() => setFormMode("namespace")}
                  className={
                    "w-full rounded-lg border px-3 py-2 text-left transition " +
                    (formMode === "namespace"
                      ? "border-emerald-500/70 bg-emerald-500/10"
                      : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700")
                  }
                >
                  <p className="text-xs font-medium text-zinc-100">Keep forms editable</p>
                  <p className="mt-0.5 text-[10px] text-zinc-400">
                    Stops form fields with the same name from overwriting each other.
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => setFormMode("flatten")}
                  className={
                    "w-full rounded-lg border px-3 py-2 text-left transition " +
                    (formMode === "flatten"
                      ? "border-emerald-500/70 bg-emerald-500/10"
                      : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700")
                  }
                >
                  <p className="text-xs font-medium text-zinc-100">Lock form entries</p>
                  <p className="mt-0.5 text-[10px] text-zinc-400">
                    Saves typed values permanently onto the page for sharing or printing.
                  </p>
                </button>
              </div>
            </div>


            {/* Last Download Summary */}
            {lastExport && (
              <div className="rounded-xl border border-emerald-500/30 bg-emerald-950/20 p-3">
                <div className="flex items-center gap-1.5 text-xs font-medium text-emerald-300">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                  <span className="truncate">Saved {lastExport.filename}</span>
                </div>
                <p className="mt-1 text-[10px] text-emerald-400/80">Original files were automatically cleared for privacy.</p>
                <div className="mt-2 grid grid-cols-2 gap-x-3 gap-y-1 font-mono text-[10px] text-zinc-400">
                  <span>Pages: {lastExport.stats.totalPages}</span>
                  <span>Bookmarks: {lastExport.stats.outlinesWritten}</span>
                  <span>Form fields: {lastExport.stats.formFieldsProcessed}</span>
                  <span>Resized: {lastExport.stats.pagesNormalized}</span>
                  <span>Rotated: {lastExport.stats.pagesRotated}</span>
                  <span>Details cleared: {lastExport.stats.metadataStripped ? "Yes" : "No"}</span>
                </div>
              </div>
            )}
          </div>

          {/* Combine CTA */}
          <div className="border-t border-zinc-800/80 p-4">
            <button
              type="button"
              disabled={includedPages.length === 0 || busyStage !== null}
              onClick={handleMerge}
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-500 px-4 py-2.5 text-xs font-semibold text-zinc-950 shadow-lg shadow-emerald-500/15 transition hover:bg-emerald-400 disabled:cursor-not-allowed disabled:bg-zinc-800 disabled:text-zinc-500 disabled:shadow-none"
            >
              {busyStage ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span className="truncate">{busyStage}</span>
                </>
              ) : (
                <>
                  <Download className="h-4 w-4" />
                  <span>
                    Combine &amp; Download ({includedPages.length}{" "}
                    {includedPages.length === 1 ? "page" : "pages"})
                  </span>
                </>
              )}
            </button>
          </div>
        </aside>
      </div>
        </>
      )}
    </div>
  );
}