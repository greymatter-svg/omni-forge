'use client';

import React, { useMemo } from 'react';
import { DeckInfo, FontMapping } from '@/engine/types';

interface FontRemapperProps {
  decks: DeckInfo[];
  mappings: FontMapping[];
  onMappingsChange: (next: FontMapping[]) => void;
}

const WINDOWS_SAFE_FONTS = new Set([
  'calibri',
  'calibri light',
  'cambria',
  'arial',
  'times new roman',
  'segoe ui',
  'georgia',
  'verdana',
  'tahoma',
  'trebuchet ms',
  'consolas',
  'courier new',
  'aptos',
]);

const TARGET_PRESETS = [
  'Times New Roman',
  'Calibri',
  'Aptos',
  'Arial',
  'Segoe UI',
  'Georgia',
  'Inter',
];

export function FontRemapper({
  decks,
  mappings,
  onMappingsChange,
}: FontRemapperProps) {
  const allFonts = useMemo(() => {
    const set = new Set<string>();
    for (const d of decks) {
      for (const f of d.fonts) set.add(f);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [decks]);

  const mappingLookup = new Map(mappings.map((m) => [m.from, m.to]));

  const updateFont = (from: string, to: string) => {
    const filtered = mappings.filter((m) => m.from !== from);
    if (to && to !== from) {
      filtered.push({ from, to });
    }
    onMappingsChange(filtered);
  };

  const unifyAllTo = (targetFont: string) => {
    const next: FontMapping[] = allFonts
      .filter((f) => f !== targetFont)
      .map((f) => ({ from: f, to: targetFont }));
    onMappingsChange(next);
  };

  return (
    <div className="flex h-full flex-col">
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] px-6 py-3">
        <div>
          <h2 className="text-sm font-medium text-zinc-100">Change Fonts</h2>
          <p className="text-xs text-zinc-500">
            Swap uncommon web fonts for standard fonts so your text stays neat in PowerPoint.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <span className="mr-1 text-xs text-zinc-500">Make all:</span>
          {['Times New Roman', 'Calibri', 'Arial'].map((preset) => (
            <button
              key={preset}
              type="button"
              onClick={() => unifyAllTo(preset)}
              className="rounded-lg bg-white/[0.06] px-2.5 py-1.5 text-xs text-zinc-200 transition hover:bg-white/[0.12]"
            >
              {preset}
            </button>
          ))}
          {mappings.length > 0 && (
            <button
              type="button"
              onClick={() => onMappingsChange([])}
              className="ml-1 text-xs text-zinc-500 hover:text-zinc-200"
            >
              Reset
            </button>
          )}
        </div>
      </div>

      <div className="flex-1 overflow-y-auto p-6">
        {allFonts.length === 0 ? (
          <div className="flex h-64 items-center justify-center rounded-2xl border border-dashed border-white/[0.08] text-sm text-zinc-500">
            No custom fonts found in your slides.
          </div>
        ) : (
          <div className="grid gap-3 sm:grid-cols-2">
            {allFonts.map((font) => {
              const isSafe = WINDOWS_SAFE_FONTS.has(font.toLowerCase());
              const mappedTo = mappingLookup.get(font) || '';

              return (
                <div
                  key={font}
                  className="flex items-center justify-between gap-3 rounded-xl border border-white/[0.07] bg-[#18181b] px-4 py-3"
                >
                  <div className="min-w-0">
                    <p className="truncate text-sm font-medium text-zinc-100" title={font}>
                      {font}
                    </p>
                    <span
                      className={`text-xs ${
                        isSafe ? 'text-zinc-500' : 'text-amber-400/90'
                      }`}
                    >
                      {isSafe ? 'Standard font' : 'Web or custom font'}
                    </span>
                  </div>

                  <select
                    value={mappedTo}
                    onChange={(e) => updateFont(font, e.target.value)}
                    className="rounded-lg border border-white/[0.08] bg-[#121214] px-3 py-1.5 text-xs text-zinc-200 focus:border-[#e86a33] focus:outline-none"
                  >
                    <option value="">Keep original</option>
                    {TARGET_PRESETS.filter((p) => p !== font).map((preset) => (
                      <option key={preset} value={preset}>
                        Change to {preset}
                      </option>
                    ))}
                  </select>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}