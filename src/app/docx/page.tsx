"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  Bookmark,
  Check,
  CheckCircle2,
  Download,
  FileStack,
  FileText,
  GripVertical,
  Image as ImageIcon,
  Layers,
  Loader2,
  RotateCcw,
  ShieldCheck,
  SlidersHorizontal,
  Table2,
  Trash2,
  Type,
  Upload,
  X,
} from "lucide-react";
import type {
  MergeStats,
  ParsedDocSummary,
  SectionBreakMode,
  SectionChunkMeta,
  StyleMergeMode,
} from "@/lib/ooxml/types";
import type {
  IncomingFilePayload,
  WorkerRequest,
  WorkerResponse,
} from "@/lib/ooxml/worker-protocol";

interface QueueSectionItem extends SectionChunkMeta {
  docColor: string;
  included: boolean;
}

const FONT_PRESETS = [
  "Times New Roman",
  "Calibri",
  "Arial",
  "Georgia",
  "Cambria",
  "Inter",
  "Garamond",
  "Verdana",
];

function formatBytes(bytes: number): string {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / (1024 * 1024)).toFixed(2) + " MB";
}

function triggerDownload(buffer: ArrayBuffer, filename: string): void {
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}

export default function DocxForgeWorkspace() {
  const workerRef = useRef<Worker | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [docs, setDocs] = useState<ParsedDocSummary[]>([]);
  const [queue, setQueue] = useState<QueueSectionItem[]>([]);
  const [activeTab, setActiveTab] = useState<"sections" | "typography">("sections");
  const [showExcluded, setShowExcluded] = useState(true);

  const [draggedId, setDraggedId] = useState<string | null>(null);
  const [dragOverId, setDragOverId] = useState<string | null>(null);
  const [isDraggingFile, setIsDraggingFile] = useState(false);

  const [busyStage, setBusyStage] = useState<string | null>(null);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);
  const [lastExport, setLastExport] = useState<{ filename: string; stats: MergeStats } | null>(
    null,
  );

  // Merge options
  const [outputFilename, setOutputFilename] = useState("merged-document.docx");
  const [styleMode, setStyleMode] = useState<StyleMergeMode>("keepEach");
  const [breakMode, setBreakMode] = useState<SectionBreakMode>("betweenDocs");
  const [fontMap, setFontMap] = useState<Record<string, string>>({});

  useEffect(() => {
    const worker = new Worker(
      new URL("../../workers/merge-docx.worker.ts", import.meta.url),
      { type: "module" },
    );
    workerRef.current = worker;

    worker.onmessage = (event: MessageEvent<WorkerResponse>) => {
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
          setDocs((prev) => [...prev, ...msg.docs]);
          const newItems: QueueSectionItem[] = msg.docs.flatMap((doc) =>
            doc.sections.map((sec) => ({
              ...sec,
              docColor: doc.colorTag,
              included: true,
            })),
          );
          setQueue((prev) => [...prev, ...newItems]);
        }
        return;
      }

      if (msg.type === "DOC_REMOVED") {
        setDocs((prev) => prev.filter((d) => d.id !== msg.docId));
        setQueue((prev) => prev.filter((item) => item.docId !== msg.docId));
        return;
      }

      if (msg.type === "CLEARED") {
        setDocs([]);
        setQueue([]);
        setFontMap({});
        setBusyStage(null);
        return;
      }

      if (msg.type === "MERGE_COMPLETE") {
        setBusyStage(null);
        triggerDownload(msg.buffer, msg.filename);
        setLastExport({ filename: msg.filename, stats: msg.stats });
        if (msg.wiped) {
          setDocs([]);
          setQueue([]);
          setFontMap({});
        }
        return;
      }

      if (msg.type === "ERROR") {
        setBusyStage(null);
        setErrorBanner(msg.message);
      }
    };

    return () => {
      worker.terminate();
      workerRef.current = null;
    };
  }, []);

  const includedSections = useMemo(() => queue.filter((s) => s.included), [queue]);

  const totalActiveWords = useMemo(
    () => includedSections.reduce((sum, s) => sum + s.wordCount, 0),
    [includedSections],
  );

  const detectedFonts = useMemo(() => {
    const set = new Set<string>();
    for (const doc of docs) {
      for (const f of doc.fonts) set.add(f);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [docs]);

  const visibleQueue = useMemo(
    () => (showExcluded ? queue : includedSections),
    [showExcluded, queue, includedSections],
  );

  const sendToWorker = (req: WorkerRequest, transfer?: Transferable[]) => {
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

    const valid = files.filter((f) => f.name.toLowerCase().endsWith(".docx"));
    if (valid.length === 0) {
      setErrorBanner("Please pick one or more Word (.docx) files.");
      return;
    }

    setErrorBanner(null);
    setBusyStage("Opening " + valid.length + " file(s)...");

    const payloads: IncomingFilePayload[] = [];
    const transfers: Transferable[] = [];
    for (const file of valid) {
      const buffer = await file.arrayBuffer();
      payloads.push({ name: file.name, buffer });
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

  const toggleSection = (id: string) => {
    setQueue((prev) =>
      prev.map((item) => (item.id === id ? { ...item, included: !item.included } : item)),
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

  const moveSection = (id: string, delta: -1 | 1) => {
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
      [...prev].sort((a, b) => {
        const da = docOrder.get(a.docId) ?? 0;
        const db = docOrder.get(b.docId) ?? 0;
        if (da !== db) return da - db;
        return a.sourceIndex - b.sourceIndex;
      }),
    );
  };

  const mapAllFontsTo = (targetFont: string) => {
    const next: Record<string, string> = {};
    for (const f of detectedFonts) {
      next[f] = targetFont;
    }
    setFontMap(next);
  };

  const handleMerge = () => {
    if (includedSections.length === 0) {
      setErrorBanner("Select at least one section to combine.");
      return;
    }
    setErrorBanner(null);
    setBusyStage("Combining your Word documents...");
    sendToWorker({
      type: "MERGE",
      options: {
        orderedSectionIds: includedSections.map((s) => s.id),
        styleMode,
        breakMode,
        isolateHeadersFooters: true,
        deduplicateMedia: true,
        transcodeModernImages: true,
        fontMap,
        outputFilename,
        clearMemoryAfterExport: true,
      },
    });
  };

  const activeFontRemapCount = Object.values(fontMap).filter((v) => v.trim().length > 0).length;

  return (
    <div className="flex h-[calc(100vh-3rem)] flex-col overflow-hidden bg-zinc-950 text-zinc-100">
      {/* Top Bar */}
      <header className="flex h-12 shrink-0 items-center justify-between border-b border-zinc-800/80 bg-zinc-950/90 px-5">
        <div className="flex items-center gap-2.5">
          <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-blue-500/15 text-blue-400 ring-1 ring-blue-500/30">
            <FileStack className="h-3.5 w-3.5" />
          </div>
          <h1 className="text-sm font-semibold tracking-tight text-zinc-50">Word Merger</h1>
          <span className="rounded-full bg-zinc-900 px-2 py-0.5 font-mono text-[10px] font-medium text-zinc-400 ring-1 ring-zinc-800">
            .docx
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
              <span>{includedSections.length} sections</span>
              <span className="text-zinc-700">|</span>
              <span>{totalActiveWords.toLocaleString()} words</span>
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
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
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
                    {lastExport.stats.totalSections}{" "}
                    {lastExport.stats.totalSections === 1 ? "section" : "sections"} ·{" "}
                    {lastExport.stats.totalWords.toLocaleString()} words · Original files cleared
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
              Combine Word documents without losing formatting
            </h2>
            <p className="mt-2.5 text-sm text-zinc-400">
              Merge .docx files right in your browser, split chapters, and reorder sections. Your
              files are never uploaded.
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
                  ? "scale-[1.01] border-blue-500 bg-blue-500/[0.06]"
                  : "border-white/[0.09] bg-[#161618] shadow-2xl shadow-black/40 hover:border-white/[0.16] hover:bg-[#19191c]"
              }`}
            >
              <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl bg-blue-500/15 text-blue-400 ring-1 ring-blue-500/25">
                <Upload className="h-5 w-5" />
              </div>

              <p className="mt-4 text-sm font-medium text-zinc-100">
                {busyStage ?? "Drop Word files here"}
              </p>
              <p className="mt-1 text-xs text-zinc-500">
                or click to pick one or more .docx files from your computer
              </p>

              <span className="mt-5 inline-flex items-center rounded-lg bg-blue-600 px-4 py-2 text-xs font-medium text-white shadow-sm transition hover:bg-blue-500">
                Choose Word files
              </span>
            </div>

            <div className="mt-6 flex flex-wrap items-center justify-center gap-x-6 gap-y-2 text-xs text-zinc-500">
              <span>Splits chapters automatically</span>
              <span className="text-zinc-700">•</span>
              <span>Keeps original styles or matches first file</span>
              <span className="text-zinc-700">•</span>
              <span>Custom page breaks</span>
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
        {/* LEFT PANE: Your Word Files */}
        <aside className="flex w-80 shrink-0 flex-col border-r border-zinc-800/80 bg-zinc-950">
          <div className="flex items-center justify-between border-b border-zinc-800/80 px-4 py-3">
            <span className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
              Your Word Files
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
              accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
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
                  ? "border-orange-500 bg-orange-500/10"
                  : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700 hover:bg-zinc-900/70")
              }
            >
              <Upload className="mb-2 h-5 w-5 text-orange-400" />
              <p className="text-xs font-medium text-zinc-200">Drop Word files here or browse</p>
              <p className="mt-1 text-[11px] text-zinc-500">
                Automatically splits chapters so you can pick and reorder them
              </p>
            </div>
          </div>

          <div className="flex-1 space-y-2 overflow-y-auto px-3 pb-4">
            {docs.length === 0 ? (
              <div className="rounded-lg border border-zinc-900 bg-zinc-900/30 p-4 text-center text-xs text-zinc-500">
                Add two or more Word documents to reorder sections, match fonts, and combine them
                into one clean file.
              </div>
            ) : (
              docs.map((doc) => {
                const docSelectedCount = queue.filter(
                  (q) => q.docId === doc.id && q.included,
                ).length;
                const allSelected = docSelectedCount === doc.sectionCount;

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
                          {formatBytes(doc.sizeBytes)} · {doc.sectionCount}{" "}
                          {doc.sectionCount === 1 ? "section" : "sections"} ·{" "}
                          {doc.totalWords.toLocaleString()} words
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
                        {docSelectedCount} of {doc.sectionCount} selected
                      </span>
                      <button
                        type="button"
                        onClick={() => setDocIncluded(doc.id, !allSelected)}
                        className="text-[10px] font-medium text-orange-400 hover:text-orange-300"
                      >
                        {allSelected ? "Uncheck all" : "Select all"}
                      </button>
                    </div>

                    {doc.warnings.length > 0 && (
                      <div className="mt-2 ml-2 rounded bg-amber-500/10 px-2 py-1 text-[10px] text-amber-300">
                        Has Word comments (they will be kept neatly on save).
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </aside>

        {/* CENTER PANE: Sections & Fonts */}
        <main className="flex min-w-0 flex-1 flex-col bg-zinc-950/60">
          <div className="flex items-center justify-between border-b border-zinc-800/80 px-5 py-2.5">
            <div className="flex items-center gap-1 rounded-lg bg-zinc-900 p-1 ring-1 ring-zinc-800">
              <button
                type="button"
                onClick={() => setActiveTab("sections")}
                className={
                  "flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition " +
                  (activeTab === "sections"
                    ? "bg-zinc-800 text-zinc-100 shadow-sm"
                    : "text-zinc-400 hover:text-zinc-200")
                }
              >
                <Layers className="h-3.5 w-3.5" />
                Sections ({queue.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveTab("typography")}
                className={
                  "flex items-center gap-1.5 rounded-md px-3 py-1 text-xs font-medium transition " +
                  (activeTab === "typography"
                    ? "bg-zinc-800 text-zinc-100 shadow-sm"
                    : "text-zinc-400 hover:text-zinc-200")
                }
              >
                <Type className="h-3.5 w-3.5" />
                Fonts ({detectedFonts.length})
                {activeFontRemapCount > 0 && (
                  <span className="rounded-full bg-orange-500/20 px-1.5 text-[10px] text-orange-300">
                    {activeFontRemapCount}
                  </span>
                )}
              </button>
            </div>

            {activeTab === "sections" && queue.length > 0 && (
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
                  title="Put sections back in their original order"
                >
                  <RotateCcw className="h-3 w-3" />
                  Reset order
                </button>
                <label className="ml-1 flex cursor-pointer items-center gap-1.5 text-zinc-400">
                  <input
                    type="checkbox"
                    checked={showExcluded}
                    onChange={(e) => setShowExcluded(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-zinc-700 bg-zinc-900 accent-orange-500"
                  />
                  Show unchecked
                </label>
              </div>
            )}
          </div>

          <div className="flex-1 overflow-y-auto p-5">
            {activeTab === "sections" ? (
              queue.length === 0 ? (
                <div className="flex h-full flex-col items-center justify-center text-center">
                  <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-zinc-900 text-zinc-500 ring-1 ring-zinc-800">
                    <FileText className="h-6 w-6" />
                  </div>
                  <h2 className="text-sm font-medium text-zinc-200">No Word files added yet</h2>
                  <p className="mt-1 max-w-md text-xs text-zinc-500">
                    Add your .docx files on the left. Each file is neatly split into chapters so
                    you can uncheck parts you do not need and drag sections into any order.
                  </p>
                </div>
              ) : (
                <div className="mx-auto max-w-3xl space-y-2.5">
                  {visibleQueue.map((item) => {
                    const exportIndex = includedSections.findIndex((s) => s.id === item.id);
                    const fullIdx = queue.findIndex((q) => q.id === item.id);
                    const isOver = dragOverId === item.id && draggedId !== item.id;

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
                          "group relative flex items-start gap-3 rounded-xl border p-3.5 transition " +
                          (isOver
                            ? "border-orange-500 bg-orange-500/10"
                            : item.included
                              ? "border-zinc-800/90 bg-zinc-900/60 hover:border-zinc-700"
                              : "border-zinc-900 bg-zinc-950/60 opacity-55")
                        }
                      >
                        <div
                          className="mt-0.5 cursor-grab text-zinc-600 active:cursor-grabbing group-hover:text-zinc-400"
                          title="Drag to reorder"
                        >
                          <GripVertical className="h-4 w-4" />
                        </div>

                        <button
                          type="button"
                          onClick={() => toggleSection(item.id)}
                          className={
                            "mt-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-md border transition " +
                            (item.included
                              ? "border-orange-500 bg-orange-500 text-zinc-950"
                              : "border-zinc-700 bg-zinc-900 text-transparent hover:border-zinc-500")
                          }
                          title={item.included ? "Skip this section" : "Include this section"}
                        >
                          <Check className="h-3.5 w-3.5 stroke-[3]" />
                        </button>

                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            {item.included && (
                              <span className="rounded bg-zinc-800 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-zinc-200">
                                #{exportIndex + 1}
                              </span>
                            )}
                            <span
                              className="inline-flex items-center gap-1.5 rounded-full px-2 py-0.5 text-[10px] font-medium text-zinc-200"
                              style={{
                                backgroundColor: item.docColor + "22",
                                border: "1px solid " + item.docColor + "55",
                              }}
                            >
                              <span
                                className="h-1.5 w-1.5 rounded-full"
                                style={{ backgroundColor: item.docColor }}
                              />
                              <span className="max-w-[160px] truncate">{item.docName}</span>
                            </span>
                            <span
                              className={
                                "rounded px-1.5 py-0.5 text-[10px] font-medium ring-1 " +
                                (item.geometry.orientation === "landscape"
                                  ? "bg-blue-500/10 text-blue-300 ring-blue-500/30"
                                  : "bg-zinc-900 text-zinc-400 ring-zinc-800")
                              }
                            >
                              {item.geometry.label} ·{" "}
                              {item.geometry.orientation === "landscape" ? "Landscape" : "Portrait"}
                            </span>
                          </div>

                          <h3 className="mt-1.5 text-sm font-medium text-zinc-100">{item.title}</h3>
                          {item.previewText && (
                            <p className="mt-0.5 line-clamp-2 text-xs text-zinc-400">
                              {item.previewText}
                            </p>
                          )}

                          <div className="mt-2.5 flex flex-wrap items-center gap-3 font-mono text-[10px] text-zinc-500">
                            <span>{item.wordCount.toLocaleString()} words</span>
                            {item.tableCount > 0 && (
                              <span className="inline-flex items-center gap-1 text-zinc-300">
                                <Table2 className="h-3 w-3" /> {item.tableCount}{" "}
                                {item.tableCount === 1 ? "table" : "tables"}
                              </span>
                            )}
                            {item.imageCount > 0 && (
                              <span className="inline-flex items-center gap-1 text-zinc-300">
                                <ImageIcon className="h-3 w-3" /> {item.imageCount}{" "}
                                {item.imageCount === 1 ? "image" : "images"}
                              </span>
                            )}
                            {item.footnoteCount > 0 && (
                              <span className="inline-flex items-center gap-1 text-zinc-300">
                                <Bookmark className="h-3 w-3" /> {item.footnoteCount}{" "}
                                {item.footnoteCount === 1 ? "footnote" : "footnotes"}
                              </span>
                            )}
                            {(item.hasHeader || item.hasFooter) && (
                              <span className="text-emerald-400/90">
                                Has{" "}
                                {[item.hasHeader ? "header" : null, item.hasFooter ? "footer" : null]
                                  .filter(Boolean)
                                  .join(" & ")}
                              </span>
                            )}
                          </div>
                        </div>

                        <div className="flex flex-col gap-1">
                          <button
                            type="button"
                            disabled={fullIdx <= 0}
                            onClick={() => moveSection(item.id, -1)}
                            className="rounded p-1 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200 disabled:opacity-25"
                            title="Move up"
                          >
                            <ArrowUp className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            disabled={fullIdx >= queue.length - 1}
                            onClick={() => moveSection(item.id, 1)}
                            className="rounded p-1 text-zinc-500 transition hover:bg-zinc-800 hover:text-zinc-200 disabled:opacity-25"
                            title="Move down"
                          >
                            <ArrowDown className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )
            ) : (
              /* Change Fonts Tab */
              <div className="mx-auto max-w-2xl">
                <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h2 className="text-sm font-semibold text-zinc-100">Change Fonts</h2>
                    <p className="text-xs text-zinc-500">
                      Swap fonts across your merged document, including headings, headers, and
                      footnotes.
                    </p>
                  </div>
                  {detectedFonts.length > 0 && (
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => mapAllFontsTo("Times New Roman")}
                        className="rounded-md border border-zinc-800 bg-zinc-900 px-2.5 py-1 text-xs text-zinc-200 hover:bg-zinc-800"
                      >
                        Make all Times New Roman
                      </button>
                      <button
                        type="button"
                        onClick={() => setFontMap({})}
                        className="rounded-md border border-zinc-800 bg-zinc-900 px-2.5 py-1 text-xs text-zinc-400 hover:text-zinc-200"
                      >
                        Reset
                      </button>
                    </div>
                  )}
                </div>

                {detectedFonts.length === 0 ? (
                  <div className="rounded-xl border border-zinc-900 bg-zinc-900/30 p-8 text-center text-xs text-zinc-500">
                    Add Word files to view or change the fonts used inside them.
                  </div>
                ) : (
                  <div className="divide-y divide-zinc-800/80 overflow-hidden rounded-xl border border-zinc-800/80 bg-zinc-900/40">
                    {detectedFonts.map((fontName) => (
                      <div
                        key={fontName}
                        className="flex items-center justify-between gap-4 px-4 py-3"
                      >
                        <div className="min-w-0">
                          <p className="truncate text-xs font-medium text-zinc-100">{fontName}</p>
                          <p className="text-[10px] text-zinc-500">Used in your files</p>
                        </div>
                        <select
                          value={fontMap[fontName] ?? ""}
                          onChange={(e) =>
                            setFontMap((prev) => ({ ...prev, [fontName]: e.target.value }))
                          }
                          className="w-52 rounded-lg border border-zinc-800 bg-zinc-950 px-2.5 py-1.5 text-xs text-zinc-200 outline-none focus:border-orange-500"
                        >
                          <option value="">Keep {fontName}</option>
                          {FONT_PRESETS.map((preset) => (
                            <option key={preset} value={preset}>
                              Change to {preset}
                            </option>
                          ))}
                        </select>
                      </div>
                    ))}
                  </div>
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
                placeholder="merged-document.docx"
                className="w-full rounded-lg border border-zinc-800 bg-zinc-900 px-3 py-2 font-mono text-xs text-zinc-100 outline-none focus:border-orange-500"
              />
            </div>

            {/* Formatting Style */}
            <div>
              <label className="mb-1.5 block text-xs font-medium text-zinc-300">
                Formatting &amp; Colors
              </label>
              <div className="space-y-1.5">
                <button
                  type="button"
                  onClick={() => setStyleMode("keepEach")}
                  className={
                    "w-full rounded-lg border px-3 py-2 text-left transition " +
                    (styleMode === "keepEach"
                      ? "border-orange-500/70 bg-orange-500/10"
                      : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700")
                  }
                >
                  <p className="text-xs font-medium text-zinc-100">
                    Keep each file&apos;s original look
                  </p>
                  <p className="mt-0.5 text-[10px] text-zinc-400">
                    Every document keeps its own colors, fonts, and spacing.
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => setStyleMode("unifyFirst")}
                  className={
                    "w-full rounded-lg border px-3 py-2 text-left transition " +
                    (styleMode === "unifyFirst"
                      ? "border-orange-500/70 bg-orange-500/10"
                      : "border-zinc-800 bg-zinc-900/40 hover:border-zinc-700")
                  }
                >
                  <p className="text-xs font-medium text-zinc-100">Match the first document</p>
                  <p className="mt-0.5 text-[10px] text-zinc-400">
                    Applies your first file&apos;s look to matching headings and text.
                  </p>
                </button>
              </div>
            </div>

            {/* Page Breaks */}
            <div>
              <label className="mb-1.5 block text-xs font-medium text-zinc-300">
                Page Breaks
              </label>
              <select
                value={breakMode}
                onChange={(e) => setBreakMode(e.target.value as SectionBreakMode)}
                className="w-full rounded-lg border border-zinc-800 bg-zinc-900 px-3 py-2 text-xs text-zinc-100 outline-none focus:border-orange-500"
              >
                <option value="betweenDocs">New page between different files</option>
                <option value="continuous">No extra page breaks (flow continuously)</option>
                <option value="nextPage">Start every section on a new page</option>
                <option value="preserve">Keep original breaks</option>
              </select>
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
                  <span>Sections: {lastExport.stats.totalSections}</span>
                  <span>Words: {lastExport.stats.totalWords.toLocaleString()}</span>
                  <span>Images: {lastExport.stats.mediaFilesWritten}</span>
                  <span>Duplicates saved: {lastExport.stats.mediaDuplicatesSaved}</span>
                  <span>Footnotes: {lastExport.stats.footnotesMerged}</span>
                  <span>Images converted: {lastExport.stats.imagesTranscoded}</span>
                </div>
              </div>
            )}
          </div>

          {/* Combine CTA */}
          <div className="border-t border-zinc-800/80 p-4">
            <button
              type="button"
              disabled={includedSections.length === 0 || busyStage !== null}
              onClick={handleMerge}
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-orange-500 px-4 py-2.5 text-xs font-semibold text-zinc-950 shadow-lg shadow-orange-500/15 transition hover:bg-orange-400 disabled:cursor-not-allowed disabled:bg-zinc-800 disabled:text-zinc-500 disabled:shadow-none"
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
                    Combine &amp; Download ({includedSections.length}{" "}
                    {includedSections.length === 1 ? "section" : "sections"})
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