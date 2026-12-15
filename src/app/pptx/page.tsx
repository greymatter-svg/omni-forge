'use client';

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Image as ImageIcon, Layers, Presentation, ShieldCheck, Trash2, Type } from 'lucide-react';
import {
  AspectRatioPreset,
  DeckInfo,
  FontMapping,
  MasterMode,
  MergeReport,
} from '@/engine/types';
import { Dropzone } from '@/components/Dropzone';
import { DeckSidebar } from '@/components/DeckSidebar';
import { QueuedSlideItem, SlideBoard } from '@/components/SlideBoard';
import { FontRemapper } from '@/components/FontRemapper';
import { MediaOverrideEntry, MediaReplacer } from '@/components/MediaReplacer';
import { ExportBar } from '@/components/ExportBar';
import type { WorkerRequest, WorkerResponse } from '@/workers/merge.worker';

const DECK_ACCENT_PALETTE = [
  '#e86a33',
  '#3b82f6',
  '#10b981',
  '#eab308',
  '#ec4899',
  '#8b5cf6',
];

type WorkspaceTab = 'slides' | 'images' | 'fonts';

interface StoredDeckBuffer {
  id: string;
  fileName: string;
  buffer: ArrayBuffer;
}

interface PendingResolver {
  resolve: (value: WorkerResponse) => void;
  reject: (reason?: unknown) => void;
}

type DeckBufferStore = Record<string, StoredDeckBuffer>;
type PendingStore = Record<string, PendingResolver>;
type OverrideStore = Record<string, MediaOverrideEntry>;

export default function HomePage() {
  const [decks, setDecks] = useState<DeckInfo[]>([]);
  const [queue, setQueue] = useState<QueuedSlideItem[]>([]);
  const [activeTab, setActiveTab] = useState<WorkspaceTab>('slides');
  const [aspectRatio, setAspectRatio] = useState<AspectRatioPreset>('16:9');
  const [masterMode, setMasterMode] = useState<MasterMode>('preserve-isolated');
  const [fontMappings, setFontMappings] = useState<FontMapping[]>([]);
  const [mediaOverrides, setMediaOverrides] = useState<OverrideStore>({});
  const [wipedAfterExport, setWipedAfterExport] = useState<boolean>(false);

  const [isInspecting, setIsInspecting] = useState(false);
  const [isMerging, setIsMerging] = useState(false);
  const [report, setReport] = useState<MergeReport | null>(null);
  const [error, setError] = useState<string | null>(null);

  const addFileInputRef = useRef<HTMLInputElement | null>(null);
  const workerRef = useRef<Worker | null>(null);
  const deckBuffersRef = useRef<DeckBufferStore>({});
  const pendingRef = useRef<PendingStore>({});
  const overridesRef = useRef<OverrideStore>({});

  useEffect(() => {
    overridesRef.current = mediaOverrides;
  }, [mediaOverrides]);

  const spawnWorker = useCallback(() => {
    if (workerRef.current) {
      workerRef.current.terminate();
      workerRef.current = null;
    }
    const worker = new Worker(
      new URL('../../workers/merge.worker.ts', import.meta.url)
    );
    worker.onmessage = (event: MessageEvent<WorkerResponse>) => {
      const msg = event.data;
      const pending = pendingRef.current[msg.requestId];
      if (!pending) return;
      delete pendingRef.current[msg.requestId];
      if (msg.type === 'ERROR') {
        pending.reject(new Error(msg.error));
      } else {
        pending.resolve(msg);
      }
    };
    workerRef.current = worker;
  }, []);

  useEffect(() => {
    spawnWorker();
    return () => {
      for (const entry of Object.values(overridesRef.current)) {
        if (entry.previewUrl.startsWith('blob:')) {
          URL.revokeObjectURL(entry.previewUrl);
        }
      }
      workerRef.current?.terminate();
      workerRef.current = null;
    };
  }, [spawnWorker]);

  const wipeWorkspaceMemory = useCallback(
    (preserveReport = false) => {
      for (const entry of Object.values(overridesRef.current)) {
        if (entry.previewUrl.startsWith('blob:')) {
          URL.revokeObjectURL(entry.previewUrl);
        }
      }
      deckBuffersRef.current = {};
      pendingRef.current = {};
      setDecks([]);
      setQueue([]);
      setFontMappings([]);
      setMediaOverrides({});
      setActiveTab('slides');
      setError(null);
      if (!preserveReport) {
        setReport(null);
        setWipedAfterExport(false);
      } else {
        setWipedAfterExport(true);
      }
      spawnWorker();
    },
    [spawnWorker]
  );

  const callWorker = useCallback(
    (payload: WorkerRequest, transfer: Transferable[] = []) => {
      return new Promise<WorkerResponse>((resolve, reject) => {
        if (!workerRef.current) {
          reject(new Error('Still getting ready — please try again in a second.'));
          return;
        }
        pendingRef.current[payload.requestId] = { resolve, reject };
        workerRef.current.postMessage(payload, transfer);
      });
    },
    []
  );

  const deckColors = useMemo(() => {
    const map: Record<string, string> = {};
    decks.forEach((d, idx) => {
      map[d.id] = DECK_ACCENT_PALETTE[idx % DECK_ACCENT_PALETTE.length];
    });
    return map;
  }, [decks]);

  const { brokenImageCount, resolvedImageCount, uniqueFontCount } = useMemo(() => {
    let broken = 0;
    let resolved = 0;
    const fonts = new Set<string>();
    for (const d of decks) {
      for (const f of d.fonts) fonts.add(f);
      for (const a of d.mediaAssets) {
        if (a.isLikelyPlaceholder) {
          broken++;
          if (mediaOverrides[`${d.id}::${a.mediaPath}`]) resolved++;
        }
      }
    }
    return {
      brokenImageCount: broken,
      resolvedImageCount: resolved,
      uniqueFontCount: fonts.size,
    };
  }, [decks, mediaOverrides]);

  const handleFilesAdded = useCallback(
    async (files: File[]) => {
      setIsInspecting(true);
      setError(null);
      setReport(null);
      setWipedAfterExport(false);

      try {
        for (const file of files) {
          const deckId = `deck_${crypto.randomUUID()}`;
          const arrayBuffer = await file.arrayBuffer();
          deckBuffersRef.current[deckId] = {
            id: deckId,
            fileName: file.name,
            buffer: arrayBuffer,
          };
          const workerCopy = arrayBuffer.slice(0);

          const res = await callWorker(
            {
              type: 'INSPECT_DECK',
              requestId: crypto.randomUUID(),
              deckId,
              fileName: file.name,
              buffer: workerCopy,
              apiOrigin: window.location.origin,
            },
            [workerCopy]
          );

          if (res.type === 'INSPECT_RESULT') {
            const info = res.deckInfo;
            setDecks((prev) => [...prev, info]);
            setQueue((prev) => [
              ...prev,
              ...info.slides.map((s) => ({
                uid: `q_${crypto.randomUUID()}`,
                deckId: info.id,
                slideIndex: s.slideIndex,
              })),
            ]);
          }
        }
      } catch (err) {
        setError(err instanceof Error ? err.message : String(err));
      } finally {
        setIsInspecting(false);
      }
    },
    [callWorker]
  );

  const handleAddAllSlides = useCallback(
    (deckId: string) => {
      const target = decks.find((d) => d.id === deckId);
      if (!target) return;
      setQueue((prev) => [
        ...prev,
        ...target.slides.map((s) => ({
          uid: `q_${crypto.randomUUID()}`,
          deckId: target.id,
          slideIndex: s.slideIndex,
        })),
      ]);
    },
    [decks]
  );

  const handleAddSingleSlide = useCallback((deckId: string, slideIndex: number) => {
    setQueue((prev) => [
      ...prev,
      { uid: `q_${crypto.randomUUID()}`, deckId, slideIndex },
    ]);
  }, []);

  const handleDuplicateSlide = useCallback((index: number) => {
    setQueue((prev) => {
      const target = prev[index];
      if (!target) return prev;
      const copy: QueuedSlideItem = {
        uid: `q_${crypto.randomUUID()}`,
        deckId: target.deckId,
        slideIndex: target.slideIndex,
      };
      const next = [...prev];
      next.splice(index + 1, 0, copy);
      return next;
    });
  }, []);

  const handleRemoveDeck = useCallback((deckId: string) => {
    delete deckBuffersRef.current[deckId];
    setDecks((prev) => prev.filter((d) => d.id !== deckId));
    setQueue((prev) => prev.filter((q) => q.deckId !== deckId));
    setMediaOverrides((prev) => {
      const next: OverrideStore = {};
      for (const [k, v] of Object.entries(prev)) {
        if (k.startsWith(`${deckId}::`)) {
          if (v.previewUrl.startsWith('blob:')) URL.revokeObjectURL(v.previewUrl);
        } else {
          next[k] = v;
        }
      }
      return next;
    });
  }, []);

  const handleMerge = useCallback(async () => {
    if (queue.length === 0) return;
    setIsMerging(true);
    setError(null);
    setReport(null);
    setWipedAfterExport(false);

    try {
      const neededDeckIds = new Set(queue.map((q) => q.deckId));
      const deckPayloads: Array<{ id: string; fileName: string; buffer: ArrayBuffer }> = [];
      const transfers: Transferable[] = [];

      for (const id of neededDeckIds) {
        const stored = deckBuffersRef.current[id];
        if (!stored) continue;
        const copy = stored.buffer.slice(0);
        deckPayloads.push({ id: stored.id, fileName: stored.fileName, buffer: copy });
        transfers.push(copy);
      }

      const overrideBuffers: Record<string, ArrayBuffer> = {};
      for (const [key, entry] of Object.entries(mediaOverrides)) {
        const copy = entry.buffer.slice(0);
        overrideBuffers[key] = copy;
        transfers.push(copy);
      }

      const res = await callWorker(
        {
          type: 'MERGE_DECKS',
          requestId: crypto.randomUUID(),
          decks: deckPayloads,
          selectedSlides: queue.map((q) => ({
            deckId: q.deckId,
            slideIndex: q.slideIndex,
          })),
          options: {
            aspectRatio,
            masterMode,
            fontMappings,
            dedupeMedia: true,
            apiOrigin: window.location.origin,
          },
          mediaOverrides: overrideBuffers,
        },
        transfers
      );

      if (res.type === 'MERGE_RESULT') {
        const blob = new Blob([res.buffer], {
          type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `merged-${new Date().toISOString().slice(0, 10)}.pptx`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);

        setReport(res.report);
        wipeWorkspaceMemory(true);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setIsMerging(false);
    }
  }, [
    queue,
    mediaOverrides,
    callWorker,
    aspectRatio,
    masterMode,
    fontMappings,
    wipeWorkspaceMemory,
  ]);

  return (
    <div className="flex min-h-[calc(100vh-3rem)] flex-col lg:h-[calc(100vh-3rem)] lg:overflow-hidden">
      <input
        ref={addFileInputRef}
        type="file"
        accept=".pptx"
        multiple
        className="hidden"
        onChange={(e) => {
          const valid = Array.from(e.target.files || []).filter((f) =>
            f.name.toLowerCase().endsWith('.pptx')
          );
          if (valid.length > 0) void handleFilesAdded(valid);
          e.target.value = '';
        }}
      />

      {/* Top Sub-Header */}
      <header className="flex h-12 shrink-0 items-center justify-between gap-4 border-b border-white/[0.07] bg-[#141416] px-4 sm:px-5">
        <div className="flex items-center gap-2.5">
          <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-[#e86a33]/15 text-[#e86a33] ring-1 ring-[#e86a33]/30">
            <Presentation className="h-3.5 w-3.5" />
          </div>
          <h1 className="text-sm font-semibold tracking-tight text-zinc-100">
            PowerPoint Merger
          </h1>
          <span className="rounded-full bg-zinc-900 px-2 py-0.5 font-mono text-[10px] font-medium text-zinc-400 ring-1 ring-zinc-800">
            .pptx
          </span>
        </div>

        {/* Center View Switcher (Only when presentations are loaded) */}
        {decks.length > 0 && (
          <nav className="flex items-center rounded-xl bg-[#0e0e10] p-1 ring-1 ring-white/[0.06]">
            <button
              type="button"
              onClick={() => setActiveTab('slides')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1 text-xs font-medium transition ${
                activeTab === 'slides'
                  ? 'bg-[#26262b] text-white shadow-sm'
                  : 'text-zinc-400 hover:text-zinc-200'
              }`}
            >
              <Layers className="h-3.5 w-3.5" />
              <span>Slides</span>
              <span className="ml-0.5 text-[11px] tabular-nums text-zinc-400">
                {queue.length}
              </span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('images')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1 text-xs font-medium transition ${
                activeTab === 'images'
                  ? 'bg-[#26262b] text-white shadow-sm'
                  : 'text-zinc-400 hover:text-zinc-200'
              }`}
            >
              <ImageIcon className="h-3.5 w-3.5" />
              <span>Images</span>
              {brokenImageCount > 0 && (
                <span className="ml-0.5 rounded-full bg-amber-500/20 px-1.5 py-0.2 text-[10px] font-semibold tabular-nums text-amber-300">
                  {brokenImageCount}
                </span>
              )}
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('fonts')}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1 text-xs font-medium transition ${
                activeTab === 'fonts'
                  ? 'bg-[#26262b] text-white shadow-sm'
                  : 'text-zinc-400 hover:text-zinc-200'
              }`}
            >
              <Type className="h-3.5 w-3.5" />
              <span>Fonts</span>
              <span className="ml-0.5 text-[11px] tabular-nums text-zinc-400">
                {uniqueFontCount}
              </span>
            </button>
          </nav>
        )}

        <div className="flex items-center gap-2">
          {decks.length > 0 ? (
            <button
              type="button"
              onClick={() => wipeWorkspaceMemory(false)}
              className="inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1.5 text-xs text-zinc-400 transition hover:bg-white/[0.06] hover:text-zinc-100"
            >
              <Trash2 className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Start over</span>
            </button>
          ) : (
            <div className="hidden items-center gap-1.5 rounded-full bg-emerald-500/10 px-2.5 py-0.5 text-xs text-emerald-400 ring-1 ring-emerald-500/20 md:flex">
              <ShieldCheck className="h-3.5 w-3.5" />
              <span>Runs locally on your device</span>
            </div>
          )}
        </div>
      </header>

      {/* Main Content */}
      {decks.length === 0 ? (
        <Dropzone
          isInspecting={isInspecting}
          report={report}
          wipedAfterExport={wipedAfterExport}
          error={error}
          onFilesAdded={handleFilesAdded}
          onDismissReport={() => {
            setReport(null);
            setWipedAfterExport(false);
          }}
        />
      ) : (
        <div className="flex min-h-0 flex-1 flex-col lg:flex-row">
          <DeckSidebar
            decks={decks}
            deckColors={deckColors}
            isInspecting={isInspecting}
            onAddDecksClick={() => addFileInputRef.current?.click()}
            onAddAllSlides={handleAddAllSlides}
            onAddSingleSlide={handleAddSingleSlide}
            onRemoveDeck={handleRemoveDeck}
          />

          <main className="min-h-0 flex-1 overflow-hidden bg-[#0f0f10]">
            {activeTab === 'slides' && (
              <SlideBoard
                decks={decks}
                deckColors={deckColors}
                queue={queue}
                brokenImageCount={brokenImageCount}
                resolvedImageCount={resolvedImageCount}
                onQueueChange={setQueue}
                onDuplicateSlide={handleDuplicateSlide}
                onOpenImagesTab={() => setActiveTab('images')}
              />
            )}

            {/* Keep MediaReplacer mounted so broken images auto-fix in background */}
            <div className={activeTab === 'images' ? 'h-full' : 'hidden'}>
              <MediaReplacer
                decks={decks}
                deckColors={deckColors}
                overrides={mediaOverrides}
                onOverrideSet={(key, entry) =>
                  setMediaOverrides((prev) => {
                    const old = prev[key];
                    if (old?.previewUrl.startsWith('blob:')) {
                      URL.revokeObjectURL(old.previewUrl);
                    }
                    return { ...prev, [key]: entry };
                  })
                }
                onOverrideClear={(key) =>
                  setMediaOverrides((prev) => {
                    const next = { ...prev };
                    const old = next[key];
                    if (old?.previewUrl.startsWith('blob:')) {
                      URL.revokeObjectURL(old.previewUrl);
                    }
                    delete next[key];
                    return next;
                  })
                }
              />
            </div>

            {activeTab === 'fonts' && (
              <FontRemapper
                decks={decks}
                mappings={fontMappings}
                onMappingsChange={setFontMappings}
              />
            )}
          </main>

          <ExportBar
            selectedCount={queue.length}
            aspectRatio={aspectRatio}
            masterMode={masterMode}
            isMerging={isMerging}
            report={report}
            error={error}
            onAspectRatioChange={setAspectRatio}
            onMasterModeChange={setMasterMode}
            onMerge={handleMerge}
          />
        </div>
      )}
    </div>
  );
}