'use client';

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Check,
  ImagePlus,
  Loader2,
  RotateCcw,
  Search,
} from 'lucide-react';
import { DeckInfo, SlideMediaAsset } from '@/engine/types';

export interface MediaOverrideEntry {
  fileName: string;
  buffer: ArrayBuffer;
  previewUrl: string;
}

interface CandidateOption {
  index: number;
  title: string;
  fetchUrl: string;
}

interface MediaReplacerProps {
  decks: DeckInfo[];
  deckColors: Record<string, string>;
  overrides: Record<string, MediaOverrideEntry>;
  onOverrideSet: (key: string, entry: MediaOverrideEntry) => void;
  onOverrideClear: (key: string) => void;
}

function getOrientation(asset: SlideMediaAsset): 'landscape' | 'portrait' | 'square' {
  if (!asset.width || !asset.height) return 'landscape';
  const ratio = asset.width / asset.height;
  if (ratio > 1.15) return 'landscape';
  if (ratio < 0.85) return 'portrait';
  return 'square';
}

export function MediaReplacer({
  decks,
  deckColors,
  overrides,
  onOverrideSet,
  onOverrideClear,
}: MediaReplacerProps) {
  const [showAllImages, setShowAllImages] = useState(false);
  const [loadingKeys, setLoadingKeys] = useState<Record<string, boolean>>({});
  const [queries, setQueries] = useState<Record<string, string>>({});
  const [editedKeys, setEditedKeys] = useState<Record<string, boolean>>({});
  const [candidatesByKey, setCandidatesByKey] = useState<Record<string, CandidateOption[]>>({});
  const [selectedIdxByKey, setSelectedIdxByKey] = useState<Record<string, number>>({});
  const [correctedByKey, setCorrectedByKey] = useState<Record<string, string>>({});
  const [errorsByKey, setErrorsByKey] = useState<Record<string, string>>({});

  const autoAttemptedRef = useRef<Set<string>>(new Set());
  const reqSeqRef = useRef<Record<string, number>>({});

  const allAssets = useMemo(() => {
    const items: Array<{ deck: DeckInfo; asset: SlideMediaAsset; key: string }> = [];
    for (const deck of decks) {
      for (const asset of deck.mediaAssets) {
        items.push({
          deck,
          asset,
          key: `${deck.id}::${asset.mediaPath}`,
        });
      }
    }
    return items.sort(
      (a, b) => Number(b.asset.isLikelyPlaceholder) - Number(a.asset.isLikelyPlaceholder)
    );
  }, [decks]);

  const applyCandidate = useCallback(
    async (asset: SlideMediaAsset, key: string, option: CandidateOption) => {
      setLoadingKeys((prev) => ({ ...prev, [key]: true }));
      try {
        const res = await fetch(option.fetchUrl);
        if (!res.ok) return false;
        const contentType = res.headers.get('content-type') || 'image/jpeg';
        const ext = contentType.includes('png') ? 'png' : 'jpg';
        const buffer = await res.arrayBuffer();
        const previewUrl = URL.createObjectURL(new Blob([buffer], { type: contentType }));

        setSelectedIdxByKey((prev) => ({ ...prev, [key]: option.index }));
        onOverrideSet(key, {
          fileName: `slide${asset.slideNumber}-photo.${ext}`,
          buffer,
          previewUrl,
        });
        return true;
      } finally {
        setLoadingKeys((prev) => {
          const next = { ...prev };
          delete next[key];
          return next;
        });
      }
    },
    [onOverrideSet]
  );

  const searchCandidates = useCallback(
    async (asset: SlideMediaAsset, key: string, queryText: string, topicAnchor: string) => {
      const q = queryText.trim();
      if (!q) return;

      const seq = (reqSeqRef.current[key] || 0) + 1;
      reqSeqRef.current[key] = seq;

      setLoadingKeys((prev) => ({ ...prev, [key]: true }));
      setErrorsByKey((prev) => {
        const next = { ...prev };
        delete next[key];
        return next;
      });
      setCorrectedByKey((prev) => {
        const next = { ...prev };
        delete next[key];
        return next;
      });

      try {
        const orientation = getOrientation(asset);
        const baseParams = new URLSearchParams({ q, orientation });
        if (topicAnchor.trim()) {
          baseParams.set('topic', topicAnchor.trim());
        }

        const searchParams = new URLSearchParams(baseParams);
        searchParams.set('action', 'search');

        const res = await fetch(`/api/resolve-image?${searchParams.toString()}`);
        if (reqSeqRef.current[key] !== seq) return;

        if (!res.ok) {
          setCandidatesByKey((prev) => ({ ...prev, [key]: [] }));
          setErrorsByKey((prev) => ({
            ...prev,
            [key]: 'No photos found. Try simpler words or upload your own image.',
          }));
          return;
        }

        const data = (await res.json()) as {
          resolvedQuery?: string;
          correctedFrom?: string;
          candidates?: Array<{ index: number; title: string }>;
        };
        if (reqSeqRef.current[key] !== seq) return;

        if (data.correctedFrom && data.resolvedQuery) {
          setCorrectedByKey((prev) => ({ ...prev, [key]: data.resolvedQuery! }));
        }

        const options: CandidateOption[] = (data.candidates || []).map((c) => {
          const fetchParams = new URLSearchParams(baseParams);
          fetchParams.set('action', 'fetch');
          fetchParams.set('idx', String(c.index));
          return {
            index: c.index,
            title: c.title,
            fetchUrl: `/api/resolve-image?${fetchParams.toString()}`,
          };
        });

        setCandidatesByKey((prev) => ({ ...prev, [key]: options }));

        for (const opt of options) {
          if (reqSeqRef.current[key] !== seq) return;
          const ok = await applyCandidate(asset, key, opt);
          if (ok) return;
        }

        setErrorsByKey((prev) => ({
          ...prev,
          [key]: 'Could not load that photo. Try another one or upload your own image.',
        }));
      } catch {
        if (reqSeqRef.current[key] === seq) {
          setErrorsByKey((prev) => ({
            ...prev,
            [key]: 'Search did not work. Try again or upload your own image.',
          }));
        }
      } finally {
        if (reqSeqRef.current[key] === seq) {
          setLoadingKeys((prev) => {
            const next = { ...prev };
            delete next[key];
            return next;
          });
        }
      }
    },
    [applyCandidate]
  );

  useEffect(() => {
    for (const { deck, asset, key } of allAssets) {
      if (!asset.isLikelyPlaceholder) continue;
      if (autoAttemptedRef.current.has(key)) continue;
      autoAttemptedRef.current.add(key);

      setQueries((prev) => (prev[key] ? prev : { ...prev, [key]: asset.suggestedQuery }));
      void searchCandidates(asset, key, asset.suggestedQuery, deck.fileName);
    }
  }, [allAssets, searchCandidates]);

  const flaggedItems = allAssets.filter((i) => i.asset.isLikelyPlaceholder);
  const visibleAssets = showAllImages
    ? allAssets
    : allAssets.filter((i) => i.asset.isLikelyPlaceholder || Boolean(overrides[i.key]));

  const handleFilePick = async (key: string, file?: File) => {
    if (!file) return;
    const buffer = await file.arrayBuffer();
    const previewUrl = URL.createObjectURL(file);
    setSelectedIdxByKey((prev) => {
      const next = { ...prev };
      delete next[key];
      return next;
    });
    onOverrideSet(key, { fileName: file.name, buffer, previewUrl });
  };

  return (
    <div className="flex h-full flex-col">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-white/[0.06] px-6 py-3">
        <div>
          <h2 className="text-sm font-medium text-zinc-100">Slide Images</h2>
          <p className="text-xs text-zinc-500">
            Replace missing or broken pictures with free photos, or drop your own image onto any card.
          </p>
        </div>

        <div className="flex items-center rounded-lg bg-white/[0.04] p-0.5 text-xs">
          <button
            type="button"
            onClick={() => setShowAllImages(false)}
            className={`rounded-md px-2.5 py-1 transition ${
              !showAllImages
                ? 'bg-white/[0.1] font-medium text-zinc-100'
                : 'text-zinc-400 hover:text-zinc-200'
            }`}
          >
            Needs fixing ({flaggedItems.length})
          </button>
          <button
            type="button"
            onClick={() => setShowAllImages(true)}
            className={`rounded-md px-2.5 py-1 transition ${
              showAllImages
                ? 'bg-white/[0.1] font-medium text-zinc-100'
                : 'text-zinc-400 hover:text-zinc-200'
            }`}
          >
            All images ({allAssets.length})
          </button>
        </div>
      </div>

      <div className="flex-1 overflow-y-auto p-6">
        {visibleAssets.length === 0 ? (
          <div className="flex h-64 flex-col items-center justify-center rounded-2xl border border-dashed border-white/[0.08] text-center">
            <p className="text-sm text-zinc-300">
              {decks.length === 0 ? 'No PowerPoint files added yet' : 'All slide images look good'}
            </p>
            <p className="mt-1 text-xs text-zinc-500">
              {decks.length === 0
                ? 'Add your .pptx files on the left to inspect and fix missing or broken slide images.'
                : `Click \u201CAll images (${allAssets.length})\u201D above if you want to swap any picture in your slides.`}
            </p>
          </div>
        ) : (
          <div className="grid gap-5 md:grid-cols-2">
            {visibleAssets.map(({ deck, asset, key }) => {
              const override = overrides[key];
              const displayPreview = override?.previewUrl || asset.previewDataUrl;
              const isLoading = Boolean(loadingKeys[key]);
              const currentQuery = queries[key] ?? asset.suggestedQuery;
              const options = candidatesByKey[key] || [];
              const selectedIdx = selectedIdxByKey[key];
              const correctedTo = correctedByKey[key];
              const errorMsg = errorsByKey[key];
              const topicAnchor = editedKeys[key] ? '' : deck.fileName;

              return (
                <div
                  key={key}
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    handleFilePick(key, e.dataTransfer.files?.[0]);
                  }}
                  className="flex flex-col justify-between rounded-2xl border border-white/[0.07] bg-[#18181b] p-4 shadow-lg shadow-black/25"
                >
                  <div>
                    <div className="flex items-center justify-between gap-2 text-xs">
                      <div className="flex min-w-0 items-center gap-2">
                        <span
                          className="h-2 w-2 shrink-0 rounded-full"
                          style={{ backgroundColor: deckColors[deck.id] || '#e86a33' }}
                        />
                        <span className="truncate font-medium text-zinc-200">
                          {deck.fileName}
                        </span>
                      </div>
                      <span className="shrink-0 rounded-md bg-white/[0.06] px-2 py-0.5 text-[11px] tabular-nums text-zinc-400">
                        Slide {asset.slideNumber}
                      </span>
                    </div>

                    <div className="relative my-3 flex h-44 items-center justify-center overflow-hidden rounded-xl border border-white/[0.06] bg-[#101012]">
                      {isLoading && (
                        <div className="absolute inset-0 z-10 flex items-center justify-center bg-black/70 text-xs text-zinc-200 backdrop-blur-[1px]">
                          <Loader2 className="mr-1.5 h-3.5 w-3.5 animate-spin text-[#e86a33]" />
                          Finding photos...
                        </div>
                      )}
                      {displayPreview ? (
                        // eslint-disable-next-line @next/next/no-img-element
                        <img
                          src={displayPreview}
                          alt={asset.altText}
                          className="max-h-full max-w-full object-contain"
                        />
                      ) : (
                        <span className="text-xs text-zinc-600">No preview</span>
                      )}
                    </div>

                    {options.length > 0 && (
                      <div className="mb-3 grid grid-cols-6 gap-1.5">
                        {options.map((opt) => {
                          const isSelected = selectedIdx === opt.index;
                          return (
                            <button
                              key={opt.index}
                              type="button"
                              onClick={() => void applyCandidate(asset, key, opt)}
                              title={opt.title}
                              className={`relative h-12 overflow-hidden rounded-lg border bg-[#101012] transition ${
                                isSelected
                                  ? 'border-[#e86a33] ring-2 ring-[#e86a33]/40'
                                  : 'border-white/[0.06] opacity-70 hover:border-white/25 hover:opacity-100'
                              }`}
                            >
                              {/* eslint-disable-next-line @next/next/no-img-element */}
                              <img
                                src={opt.fetchUrl}
                                alt={opt.title}
                                loading="lazy"
                                className="h-full w-full object-cover"
                              />
                            </button>
                          );
                        })}
                      </div>
                    )}

                    <div className="flex items-center gap-2">
                      <input
                        type="text"
                        value={currentQuery}
                        onChange={(e) => {
                          setQueries((prev) => ({ ...prev, [key]: e.target.value }));
                          setEditedKeys((prev) => ({ ...prev, [key]: true }));
                        }}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            void searchCandidates(asset, key, currentQuery, '');
                          }
                        }}
                        placeholder="Type what you want to find and press Enter..."
                        className="flex-1 rounded-lg border border-white/[0.08] bg-[#121214] px-3 py-1.5 text-xs text-zinc-200 placeholder:text-zinc-600 focus:border-[#e86a33] focus:outline-none"
                      />
                      <button
                        type="button"
                        disabled={isLoading}
                        onClick={() => void searchCandidates(asset, key, currentQuery, topicAnchor)}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-white/[0.07] px-3 py-1.5 text-xs font-medium text-zinc-200 transition hover:bg-white/[0.12] disabled:opacity-50"
                      >
                        <Search className="h-3.5 w-3.5" />
                        Search
                      </button>
                    </div>

                    {correctedTo && (
                      <p className="mt-1.5 text-[11px] text-zinc-400">
                        Searched for &ldquo;{correctedTo}&rdquo;
                      </p>
                    )}

                    <p className="mt-1.5 text-[11px] text-zinc-500">
                      {errorMsg ? (
                        <span className="inline-flex items-center gap-1 text-amber-400">
                          <AlertCircle className="h-3.5 w-3.5 shrink-0" /> {errorMsg}
                        </span>
                      ) : override ? (
                        <span className="inline-flex items-center gap-1 text-emerald-400">
                          <Check className="h-3.5 w-3.5 shrink-0" /> Replaced with {override.fileName}
                        </span>
                      ) : (
                        `${(asset.byteSize / 1024).toFixed(1)} KB · ${asset.mediaPath.split('/').pop()}`
                      )}
                    </p>
                  </div>

                  <div className="mt-3 flex items-center gap-2">
                    <label className="flex flex-1 cursor-pointer items-center justify-center gap-1.5 rounded-lg border border-white/[0.08] bg-white/[0.04] px-3 py-2 text-xs font-medium text-zinc-200 transition hover:bg-white/[0.09]">
                      <ImagePlus className="h-3.5 w-3.5 text-[#e86a33]" />
                      <span>Upload your own photo</span>
                      <input
                        type="file"
                        accept="image/png,image/jpeg,image/webp,image/gif"
                        className="hidden"
                        onChange={(e) => {
                          handleFilePick(key, e.target.files?.[0]);
                          e.target.value = '';
                        }}
                      />
                    </label>

                    {override && (
                      <button
                        type="button"
                        onClick={() => {
                          setSelectedIdxByKey((prev) => {
                            const next = { ...prev };
                            delete next[key];
                            return next;
                          });
                          onOverrideClear(key);
                        }}
                        title="Undo change"
                        className="rounded-lg border border-white/[0.08] bg-white/[0.04] p-2 text-zinc-400 transition hover:bg-white/[0.09] hover:text-zinc-100"
                      >
                        <RotateCcw className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}