'use client';

import React from 'react';
import { AlertTriangle, Check, Download, RefreshCw } from 'lucide-react';
import { AspectRatioPreset, MasterMode, MergeReport } from '@/engine/types';

interface ExportBarProps {
  selectedCount: number;
  aspectRatio: AspectRatioPreset;
  masterMode: MasterMode;
  isMerging: boolean;
  report: MergeReport | null;
  wipedAfterExport?: boolean;
  error: string | null;
  onAspectRatioChange: (val: AspectRatioPreset) => void;
  onMasterModeChange: (val: MasterMode) => void;
  onMerge: () => void;
}

export function ExportBar({
  selectedCount,
  aspectRatio,
  masterMode,
  isMerging,
  report,
  wipedAfterExport,
  error,
  onAspectRatioChange,
  onMasterModeChange,
  onMerge,
}: ExportBarProps) {
  return (
    <aside className="flex w-full shrink-0 flex-col justify-between border-t border-white/[0.07] bg-[#141416] p-5 lg:w-80 lg:border-l lg:border-t-0">
      <div className="space-y-5">
        <div>
          <h2 className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
            Merge Options
          </h2>
        </div>

        {/* Slide Size */}
        <div className="space-y-2">
          <label className="block text-xs font-medium text-zinc-300">
            Slide Size
          </label>
          <div className="grid grid-cols-3 gap-1 rounded-xl bg-[#101012] p-1 ring-1 ring-white/[0.06]">
            {(
              [
                { value: '16:9', label: 'Wide 16:9' },
                { value: '4:3', label: 'Classic 4:3' },
                { value: 'keep-first', label: 'Match 1st' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.value}
                type="button"
                onClick={() => onAspectRatioChange(opt.value)}
                className={`rounded-lg py-1.5 text-xs font-medium transition ${
                  aspectRatio === opt.value
                    ? 'bg-[#26262b] text-white shadow-sm'
                    : 'text-zinc-500 hover:text-zinc-200'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        {/* Design & Colors */}
        <div className="space-y-2">
          <label className="block text-xs font-medium text-zinc-300">
            Design &amp; Colors
          </label>
          <div className="grid grid-cols-2 gap-1 rounded-xl bg-[#101012] p-1 ring-1 ring-white/[0.06]">
            {(
              [
                { value: 'preserve-isolated', label: 'Keep each look' },
                { value: 'unify-first', label: 'Match 1st file' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.value}
                type="button"
                onClick={() => onMasterModeChange(opt.value)}
                className={`rounded-lg py-1.5 text-xs font-medium transition ${
                  masterMode === opt.value
                    ? 'bg-[#26262b] text-white shadow-sm'
                    : 'text-zinc-500 hover:text-zinc-200'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
          <p className="text-[11px] text-zinc-500">
            {masterMode === 'preserve-isolated'
              ? 'Each presentation keeps its own colors, backgrounds, and layouts.'
              : 'Applies your first file’s colors and design to all slides.'}
          </p>
        </div>


        {error && (
          <div className="flex items-start gap-2 rounded-xl border border-rose-500/30 bg-rose-950/30 p-3 text-xs text-rose-200">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-400" />
            <p>{error}</p>
          </div>
        )}

        {report && (
          <div className="rounded-xl border border-emerald-500/20 bg-emerald-950/20 p-3.5 text-xs">
            <div className="flex items-center gap-2 font-medium text-emerald-300">
              <Check className="h-3.5 w-3.5" />
              <span>
                {report.validationErrors.length === 0
                  ? 'Saved & checked'
                  : `${report.validationErrors.length} small note(s)`}
              </span>
            </div>
            <div className="mt-2 space-y-1 text-[11px] text-zinc-400">
              {wipedAfterExport && (
                <p className="text-emerald-400/80">
                  Original files were automatically cleared for privacy.
                </p>
              )}
              <p>Total slides: {report.totalSlides}</p>
              <p>Auto-resized: {report.scaledSlidesCount}</p>
              <p>
                Duplicate images saved: {report.dedupedMediaCount}
                {report.savedBytes > 0
                  ? ` (-${Math.round(report.savedBytes / 1024)} KB)`
                  : ''}
              </p>
            </div>
          </div>
        )}
      </div>

      {/* Primary Action */}
      <div className="mt-6 border-t border-white/[0.06] pt-4">
        <button
          type="button"
          disabled={selectedCount === 0 || isMerging}
          onClick={onMerge}
          className="flex w-full items-center justify-center gap-2 rounded-xl bg-[#e86a33] px-4 py-3 text-sm font-semibold text-white shadow-lg shadow-[#e86a33]/20 transition hover:bg-[#f07a46] disabled:cursor-not-allowed disabled:opacity-40"
        >
          {isMerging ? (
            <>
              <RefreshCw className="h-4 w-4 animate-spin" />
              Combining...
            </>
          ) : (
            <>
              <Download className="h-4 w-4" />
              Combine &amp; Download ({selectedCount}{' '}
              {selectedCount === 1 ? 'Slide' : 'Slides'})
            </>
          )}
        </button>
        <p className="mt-2.5 text-center text-[11px] text-zinc-500">
          Stays on your device · Zero uploads
        </p>
      </div>
    </aside>
  );
}