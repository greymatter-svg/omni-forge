'use client';

import React, { useCallback, useRef, useState } from 'react';
import { Check, Upload, X, AlertTriangle } from 'lucide-react';
import { MergeReport } from '@/engine/types';

interface DropzoneProps {
  isInspecting: boolean;
  report: MergeReport | null;
  wipedAfterExport: boolean;
  error: string | null;
  onFilesAdded: (files: File[]) => void;
  onDismissReport: () => void;
}

export function Dropzone({
  isInspecting,
  report,
  wipedAfterExport,
  error,
  onFilesAdded,
  onDismissReport,
}: DropzoneProps) {
  const [isDragging, setIsDragging] = useState(false);
  const inputRef = useRef<HTMLInputElement | null>(null);

  const handleFiles = useCallback(
    (fileList: FileList | null) => {
      if (!fileList) return;
      const valid = Array.from(fileList).filter((f) =>
        f.name.toLowerCase().endsWith('.pptx')
      );
      if (valid.length > 0) onFilesAdded(valid);
    },
    [onFilesAdded]
  );

  return (
    <div
      className="relative flex flex-1 flex-col items-center justify-center px-6 py-12"
      style={{
        backgroundImage:
          'radial-gradient(rgba(255,255,255,0.06) 1px, transparent 1px)',
        backgroundSize: '24px 24px',
      }}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".pptx"
        multiple
        className="hidden"
        onChange={(e) => {
          handleFiles(e.target.files);
          e.target.value = '';
        }}
      />

      {report && (
        <div className="mb-6 flex w-full max-w-xl items-center justify-between gap-3 rounded-xl border border-emerald-500/25 bg-[#161a18] px-4 py-3 text-sm text-zinc-200 shadow-lg">
          <div className="flex items-center gap-2.5">
            <div className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full bg-emerald-500/15 text-emerald-400">
              <Check className="h-3.5 w-3.5" />
            </div>
            <div>
              <p className="font-medium">
                Saved {report.totalSlides}{' '}
                {report.totalSlides === 1 ? 'slide' : 'slides'}
              </p>
              <p className="text-xs text-zinc-400">
                {report.outputDimensions.label}
                {wipedAfterExport ? ' · Original files cleared for privacy' : ''}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onDismissReport}
            className="rounded-lg p-1 text-zinc-500 hover:bg-white/5 hover:text-zinc-200"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      )}

      {error && (
        <div className="mb-6 flex w-full max-w-xl items-start gap-2.5 rounded-xl border border-rose-500/30 bg-rose-950/30 px-4 py-3 text-sm text-rose-200">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-400" />
          <p>{error}</p>
        </div>
      )}

      <div className="w-full max-w-xl text-center">
        <h1 className="text-2xl font-semibold tracking-tight text-zinc-100 sm:text-3xl">
          Combine PowerPoint files without messing up your slides
        </h1>
        <p className="mt-2.5 text-sm text-zinc-400">
          Merge presentations from PowerPoint, Canva, Gamma, or Google Slides right in your
          browser. Your files are never uploaded.
        </p>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            handleFiles(e.dataTransfer.files);
          }}
          onClick={() => inputRef.current?.click()}
          className={`mt-8 cursor-pointer rounded-2xl border p-10 transition-all ${
            isDragging
              ? 'border-[#e86a33] bg-[#e86a33]/[0.06] scale-[1.01]'
              : 'border-white/[0.09] bg-[#161618] shadow-2xl shadow-black/40 hover:border-white/[0.16] hover:bg-[#19191c]'
          }`}
        >
          <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl bg-[#e86a33]/15 text-[#e86a33] ring-1 ring-[#e86a33]/25">
            <Upload className="h-5 w-5" />
          </div>

          <p className="mt-4 text-sm font-medium text-zinc-100">
            {isInspecting
              ? 'Opening your presentation...'
              : 'Drop PowerPoint files here'}
          </p>
          <p className="mt-1 text-xs text-zinc-500">
            or click to pick one or more .pptx files from your computer
          </p>

          <span className="mt-5 inline-flex items-center rounded-lg bg-[#e86a33] px-4 py-2 text-xs font-medium text-white shadow-sm transition hover:bg-[#f07a46]">
            Choose PowerPoint files
          </span>
        </div>

        <div className="mt-6 flex flex-wrap items-center justify-center gap-x-6 gap-y-2 text-xs text-zinc-500">
          <span>Keeps each file&apos;s colors &amp; design</span>
          <span className="text-zinc-700">•</span>
          <span>Auto-fits different slide sizes</span>
          <span className="text-zinc-700">•</span>
          <span>Fixes missing or broken images</span>
        </div>
      </div>
    </div>
  );
}