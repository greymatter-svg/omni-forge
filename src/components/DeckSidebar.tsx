'use client';

import React, { useState } from 'react';
import { ChevronDown, ChevronRight, FolderPlus, Plus, Trash2, Upload } from 'lucide-react';
import { DeckInfo, SourceTool } from '@/engine/types';

interface DeckSidebarProps {
  decks: DeckInfo[];
  deckColors: Record<string, string>;
  isInspecting: boolean;
  onAddDecksClick: () => void;
  onFilesAdded: (files: File[]) => void;
  onAddAllSlides: (deckId: string) => void;
  onAddSingleSlide: (deckId: string, slideIndex: number) => void;
  onRemoveDeck: (deckId: string) => void;
}

const SOURCE_LABELS: Record<SourceTool, string> = {
  gamma: 'Gamma',
  canva: 'Canva',
  'google-slides': 'Google Slides',
  powerpoint: 'PowerPoint',
  unknown: 'PowerPoint',
};

export function DeckSidebar({
  decks,
  deckColors,
  isInspecting,
  onAddDecksClick,
  onFilesAdded,
  onAddAllSlides,
  onAddSingleSlide,
  onRemoveDeck,
}: DeckSidebarProps) {
  const [collapsed, setCollapsed] = useState<Record<string, boolean>>({});
  const [isDragging, setIsDragging] = useState(false);

  return (
    <aside className="flex w-full shrink-0 flex-col border-b border-white/[0.07] bg-[#141416] lg:w-72 lg:border-b-0 lg:border-r">
      <div className="flex items-center justify-between border-b border-white/[0.06] px-4 py-3">
        <span className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
          Your Files ({decks.length})
        </span>
        <button
          type="button"
          onClick={onAddDecksClick}
          className="inline-flex items-center gap-1.5 rounded-lg bg-white/[0.06] px-2.5 py-1.5 text-xs font-medium text-zinc-200 transition hover:bg-white/[0.11]"
        >
          <FolderPlus className="h-3.5 w-3.5 text-[#e86a33]" />
          Add files
        </button>
      </div>

      <div className="p-3">
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const valid = Array.from(e.dataTransfer.files || []).filter((f) =>
              f.name.toLowerCase().endsWith('.pptx')
            );
            if (valid.length > 0) onFilesAdded(valid);
          }}
          onClick={onAddDecksClick}
          className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed px-4 py-6 text-center transition ${
            isDragging
              ? 'border-[#e86a33] bg-[#e86a33]/10'
              : 'border-white/[0.1] bg-white/[0.02] hover:border-white/[0.18] hover:bg-white/[0.04]'
          }`}
        >
          <Upload className="mb-2 h-5 w-5 text-[#e86a33]" />
          <p className="text-xs font-medium text-zinc-200">
            Drop PowerPoint files here or browse
          </p>
          <p className="mt-1 text-[11px] text-zinc-500">
            Keeps themes and layouts intact so you can reorder slides
          </p>
        </div>
      </div>

      {isInspecting && (
        <div className="mx-3 mb-2 rounded-lg bg-white/[0.04] px-3 py-2 text-xs text-zinc-400">
          Opening presentation...
        </div>
      )}

      <div className="flex-1 space-y-2 overflow-y-auto px-3 pb-4">
        {decks.length === 0 ? (
          <div className="rounded-lg border border-white/[0.06] bg-white/[0.02] p-4 text-center text-xs text-zinc-500">
            Add two or more PowerPoint decks to pick slides, fix broken images, unify fonts, and
            combine them into one file.
          </div>
        ) : (
          decks.map((deck) => {
          const isCollapsed = Boolean(collapsed[deck.id]);
          const accent = deckColors[deck.id] || '#e86a33';

          return (
            <div
              key={deck.id}
              className="overflow-hidden rounded-xl border border-white/[0.06] bg-[#1a1a1d]"
            >
              <div className="flex items-start justify-between gap-2 px-3 py-2.5">
                <button
                  type="button"
                  onClick={() =>
                    setCollapsed((prev) => ({
                      ...prev,
                      [deck.id]: !prev[deck.id],
                    }))
                  }
                  className="flex min-w-0 flex-1 items-start gap-2 text-left"
                >
                  <span className="mt-0.5 text-zinc-500">
                    {isCollapsed ? (
                      <ChevronRight className="h-3.5 w-3.5" />
                    ) : (
                      <ChevronDown className="h-3.5 w-3.5" />
                    )}
                  </span>
                  <div className="min-w-0">
                    <div className="flex items-center gap-1.5">
                      <span
                        className="h-2 w-2 shrink-0 rounded-full"
                        style={{ backgroundColor: accent }}
                      />
                      <span
                        className="truncate text-xs font-medium text-zinc-100"
                        title={deck.fileName}
                      >
                        {deck.fileName}
                      </span>
                    </div>
                    <p className="mt-0.5 text-[11px] text-zinc-500">
                      {deck.slides.length} {deck.slides.length === 1 ? 'slide' : 'slides'} ·{' '}
                      {deck.dimensions.label.split(' ')[0]} · {SOURCE_LABELS[deck.sourceTool]}
                    </p>
                  </div>
                </button>

                <div className="flex shrink-0 items-center gap-0.5">
                  <button
                    type="button"
                    onClick={() => onAddAllSlides(deck.id)}
                    title="Add all slides from this file"
                    className="rounded-md px-1.5 py-1 text-[11px] font-medium text-zinc-400 transition hover:bg-white/[0.07] hover:text-zinc-100"
                  >
                    +All
                  </button>
                  <button
                    type="button"
                    onClick={() => onRemoveDeck(deck.id)}
                    title="Remove file"
                    className="rounded-md p-1 text-zinc-500 transition hover:bg-white/[0.07] hover:text-rose-400"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              {!isCollapsed && (
                <div className="max-h-52 space-y-0.5 overflow-y-auto border-t border-white/[0.05] bg-[#141417] p-1.5">
                  {deck.slides.map((slide) => (
                    <div
                      key={slide.slideIndex}
                      className="group flex items-center justify-between gap-2 rounded-lg px-2 py-1.5 text-xs transition hover:bg-white/[0.05]"
                    >
                      <div className="flex min-w-0 items-center gap-2">
                        <span className="w-4 shrink-0 text-right text-[11px] tabular-nums text-zinc-500">
                          {slide.slideNumber}
                        </span>
                        <span className="truncate text-zinc-300">
                          {slide.title}
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => onAddSingleSlide(deck.id, slide.slideIndex)}
                        title="Add this slide"
                        className="shrink-0 rounded p-1 text-zinc-500 opacity-60 transition hover:bg-[#e86a33] hover:text-white group-hover:opacity-100"
                      >
                        <Plus className="h-3 w-3" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
          })
        )}
      </div>
    </aside>
  );
}