'use client';

import React from 'react';
import {
  DndContext,
  DragEndEvent,
  KeyboardSensor,
  PointerSensor,
  closestCenter,
  useSensor,
  useSensors,
} from '@dnd-kit/core';
import {
  SortableContext,
  arrayMove,
  rectSortingStrategy,
  sortableKeyboardCoordinates,
  useSortable,
} from '@dnd-kit/sortable';
import { CSS } from '@dnd-kit/utilities';
import {
  AlertCircle,
  ArrowRight,
  BarChart3,
  Copy,
  Presentation,
  Shapes,
  StickyNote,
  X,
} from 'lucide-react';
import { DeckInfo, SlideInfo } from '@/engine/types';

export interface QueuedSlideItem {
  uid: string;
  deckId: string;
  slideIndex: number;
}

interface SlideBoardProps {
  decks: DeckInfo[];
  deckColors: Record<string, string>;
  queue: QueuedSlideItem[];
  brokenImageCount: number;
  resolvedImageCount: number;
  onQueueChange: (next: QueuedSlideItem[]) => void;
  onDuplicateSlide: (index: number) => void;
  onOpenImagesTab: () => void;
}

interface SortableSlideTileProps {
  item: QueuedSlideItem;
  position: number;
  deck?: DeckInfo;
  slide?: SlideInfo;
  accentColor: string;
  onDuplicate: () => void;
  onRemove: (uid: string) => void;
}

function SortableSlideTile({
  item,
  position,
  deck,
  slide,
  accentColor,
  onDuplicate,
  onRemove,
}: SortableSlideTileProps) {
  const {
    attributes,
    listeners,
    setNodeRef,
    transform,
    transition,
    isDragging,
  } = useSortable({ id: item.uid });

  const style: React.CSSProperties = {
    transform: CSS.Transform.toString(transform),
    transition,
    zIndex: isDragging ? 40 : undefined,
  };

  if (!deck || !slide) return null;

  return (
    <div
      ref={setNodeRef}
      style={style}
      className={`group flex flex-col ${isDragging ? 'opacity-90' : ''}`}
    >
      {/* 16:9 Slide Frame — entire card is draggable */}
      <div
        {...attributes}
        {...listeners}
        className={`relative flex aspect-video cursor-grab flex-col justify-between overflow-hidden rounded-xl border bg-[#1b1b1f] p-3.5 shadow-md shadow-black/30 transition active:cursor-grabbing ${
          isDragging
            ? 'border-[#e86a33] ring-2 ring-[#e86a33]/35'
            : 'border-white/[0.08] hover:border-white/[0.2] hover:bg-[#1f1f24]'
        }`}
      >
        <div
          className="absolute inset-x-0 top-0 h-[3px]"
          style={{ backgroundColor: accentColor }}
        />

        {/* Hover Actions */}
        <div
          className="absolute right-2 top-2.5 flex items-center gap-1 opacity-0 transition group-hover:opacity-100"
          onPointerDown={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            onClick={onDuplicate}
            title="Make a copy"
            className="rounded-md bg-black/65 p-1 text-zinc-300 backdrop-blur transition hover:bg-black hover:text-white"
          >
            <Copy className="h-3 w-3" />
          </button>
          <button
            type="button"
            onClick={() => onRemove(item.uid)}
            title="Remove slide"
            className="rounded-md bg-black/65 p-1 text-zinc-300 backdrop-blur transition hover:bg-rose-600 hover:text-white"
          >
            <X className="h-3 w-3" />
          </button>
        </div>

        {/* Slide Title Preview */}
        <p className="mt-1 line-clamp-3 pr-10 text-xs font-medium leading-relaxed text-zinc-100">
          {slide.title}
        </p>

        {/* Bottom Metadata Chips */}
        <div className="flex flex-wrap items-center gap-1.5 pt-2">
          {slide.hasCharts && (
            <span className="inline-flex items-center gap-1 rounded-md bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-zinc-300">
              <BarChart3 className="h-2.5 w-2.5" /> Chart
            </span>
          )}
          {slide.hasSmartArt && (
            <span className="inline-flex items-center gap-1 rounded-md bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-zinc-300">
              <Shapes className="h-2.5 w-2.5" /> Diagram
            </span>
          )}
          {slide.hasNotes && (
            <span className="inline-flex items-center gap-1 rounded-md bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-zinc-400">
              <StickyNote className="h-2.5 w-2.5" /> Notes
            </span>
          )}
        </div>
      </div>

      {/* Slide Footer Caption */}
      <div className="mt-2 flex items-center justify-between px-1 text-[11px]">
        <div className="flex min-w-0 items-center gap-1.5">
          <span className="font-semibold tabular-nums text-zinc-300">
            {position + 1}
          </span>
          <span className="truncate text-zinc-500" title={deck.fileName}>
            {deck.fileName}
          </span>
        </div>
        <span className="shrink-0 tabular-nums text-zinc-600">
          Slide {slide.slideNumber}
        </span>
      </div>
    </div>
  );
}

export function SlideBoard({
  decks,
  deckColors,
  queue,
  brokenImageCount,
  resolvedImageCount,
  onQueueChange,
  onDuplicateSlide,
  onOpenImagesTab,
}: SlideBoardProps) {
  const sensors = useSensors(
    useSensor(PointerSensor, { activationConstraint: { distance: 6 } }),
    useSensor(KeyboardSensor, { coordinateGetter: sortableKeyboardCoordinates })
  );

  const deckMap = new Map(decks.map((d) => [d.id, d]));

  const handleDragEnd = (event: DragEndEvent) => {
    const { active, over } = event;
    if (!over || active.id === over.id) return;
    const oldIndex = queue.findIndex((i) => i.uid === active.id);
    const newIndex = queue.findIndex((i) => i.uid === over.id);
    if (oldIndex !== -1 && newIndex !== -1) {
      onQueueChange(arrayMove(queue, oldIndex, newIndex));
    }
  };

  return (
    <div className="flex h-full flex-col">
      {/* Compact Canvas Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-white/[0.06] px-6 py-3">
        <div className="flex items-center gap-3">
          <h2 className="text-sm font-medium text-zinc-100">Slide Order</h2>
          <span className="text-xs text-zinc-500">Drag any slide to move it</span>
        </div>

        {queue.length > 0 && (
          <button
            type="button"
            onClick={() => onQueueChange([])}
            className="text-xs text-zinc-500 transition hover:text-zinc-200"
          >
            Clear all
          </button>
        )}
      </div>

      <div className="flex-1 overflow-y-auto p-6">
        {brokenImageCount > 0 && (
          <button
            type="button"
            onClick={onOpenImagesTab}
            className="mb-5 flex w-full items-center justify-between gap-3 rounded-xl border border-amber-500/25 bg-amber-500/[0.07] px-4 py-2.5 text-left text-xs transition hover:bg-amber-500/[0.11]"
          >
            <div className="flex items-center gap-2.5 text-amber-200">
              <AlertCircle className="h-4 w-4 shrink-0 text-amber-400" />
              <span>
                {brokenImageCount} missing or broken{' '}
                {brokenImageCount === 1 ? 'image' : 'images'} found
                {resolvedImageCount > 0
                  ? ` (${resolvedImageCount} auto-fixed — take a quick look or upload your own)`
                  : ' — open the Images tab to fix'}
              </span>
            </div>
            <span className="inline-flex shrink-0 items-center gap-1 font-medium text-amber-300">
              Fix images
              <ArrowRight className="h-3.5 w-3.5" />
            </span>
          </button>
        )}

        {queue.length === 0 ? (
          decks.length === 0 ? (
            <div className="flex h-full flex-col items-center justify-center text-center">
              <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-zinc-900 text-zinc-500 ring-1 ring-zinc-800">
                <Presentation className="h-6 w-6" />
              </div>
              <h2 className="text-sm font-medium text-zinc-200">
                No PowerPoint files added yet
              </h2>
              <p className="mt-1 max-w-md text-xs text-zinc-500">
                Add your .pptx files on the left. Pick individual slides, fix missing or broken
                images, unify fonts, and drag slides into any order.
              </p>
            </div>
          ) : (
            <div className="flex h-72 flex-col items-center justify-center rounded-2xl border border-dashed border-white/[0.08] text-center">
              <p className="text-sm text-zinc-400">No slides selected yet</p>
              <p className="mt-1 text-xs text-zinc-500">
                Pick slides from your files on the left, or click +All to add an entire presentation.
              </p>
            </div>
          )
        ) : (
          <DndContext
            sensors={sensors}
            collisionDetection={closestCenter}
            onDragEnd={handleDragEnd}
          >
            <SortableContext
              items={queue.map((q) => q.uid)}
              strategy={rectSortingStrategy}
            >
              <div className="grid grid-cols-1 gap-5 sm:grid-cols-2 xl:grid-cols-3">
                {queue.map((item, idx) => {
                  const deck = deckMap.get(item.deckId);
                  const slide = deck?.slides[item.slideIndex];
                  return (
                    <SortableSlideTile
                      key={item.uid}
                      item={item}
                      position={idx}
                      deck={deck}
                      slide={slide}
                      accentColor={deckColors[item.deckId] || '#e86a33'}
                      onDuplicate={() => onDuplicateSlide(idx)}
                      onRemove={(uid) =>
                        onQueueChange(queue.filter((q) => q.uid !== uid))
                      }
                    />
                  );
                })}
              </div>
            </SortableContext>
          </DndContext>
        )}
      </div>
    </div>
  );
}