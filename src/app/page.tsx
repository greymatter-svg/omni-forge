import Link from "next/link";
import {
  ArrowRight,
  Database,
  Eraser,
  FileCheck2,
  FileStack,
  FileText,
  Gauge,
  Layers,
  Lock,
  Presentation,
  Sparkles,
  Zap,
} from "lucide-react";

const TOOLS = [
  {
    href: "/pptx",
    name: "PowerPoint Merger",
    ext: ".pptx",
    icon: Presentation,
    accent: "text-[#e86a33] bg-[#e86a33]/10 ring-[#e86a33]/30",
    summary:
      "Combine multiple presentations and reorder individual slides without losing your themes, colors, or layouts.",
    highlights: [
      "Keeps each presentation's design intact",
      "Auto-fixes mismatched slide sizes and broken images",
      "Drag and drop to pick and reorder slides",
    ],
  },
  {
    href: "/docx",
    name: "Word Merger",
    ext: ".docx",
    icon: FileStack,
    accent: "text-blue-400 bg-blue-500/10 ring-blue-500/30",
    summary:
      "Combine Word documents or pick specific chapters while keeping your fonts, lists, headers, and page layouts clean.",
    highlights: [
      "Preserves original colors, fonts, and spacing",
      "Keeps portrait and landscape pages intact",
      "Fixes broken numbered lists and footnotes",
    ],
  },
  {
    href: "/pdf",
    name: "PDF Merger",
    ext: ".pdf",
    icon: FileText,
    accent: "text-emerald-400 bg-emerald-500/10 ring-emerald-500/30",
    summary:
      "Merge PDFs, rearrange or rotate pages with visual previews, and keep bookmarks and fillable forms working.",
    highlights: [
      "Keeps clickable Table of Contents bookmarks",
      "Keeps fillable forms editable or locks them in",
      "Rotate pages and match A4 or Letter sizes",
    ],
  },
];

const DIFFERENCES = [
  {
    icon: Lock,
    title: "Never leaves your device",
    body: "Unlike typical online mergers, your documents are never uploaded to a remote server.",
  },
  {
    icon: Eraser,
    title: "Auto-wiped after download",
    body: "As soon as your merged file downloads, your original files are automatically cleared from memory.",
  },
  {
    icon: Database,
    title: "No database, no accounts",
    body: "We don't store files, track history, or force sign-ups and daily file limits.",
  },
  {
    icon: Zap,
    title: "Formatting stays intact",
    body: "Built to prevent the broken themes, shifted lists, and missing bookmarks other tools leave behind.",
  },
  {
    icon: Layers,
    title: "No broken themes across slide tools",
    body: "Merges decks from PowerPoint, Canva, Gamma, and Google Slides while auto-fitting mismatched slide sizes and repairing broken image links instead of flattening styles.",
  },
  {
    icon: FileCheck2,
    title: "Document structure stays intact",
    body: "Preserves mixed portrait/landscape layouts, numbered lists, and footnotes in Word, plus clickable Table of Contents bookmarks and fillable forms in PDFs.",
  },
  {
    icon: Gauge,
    title: "No upload queues, file-size paywalls, or watermarks",
    body: "Because processing happens directly in browser memory, there is no waiting for server uploads, no artificial daily limits, and no branding stamped onto your files.",
  },
];

export default function OmniHubPage() {
  return (
    <main className="mx-auto flex min-h-[calc(100vh-3rem)] max-w-6xl flex-col justify-start px-6 pt-8 pb-12">
      <div className="max-w-2xl">
        <div className="mb-4 inline-flex items-center gap-2 rounded-full border border-zinc-800 bg-zinc-900/70 px-3 py-1 text-xs text-zinc-300">
          <Sparkles className="h-3.5 w-3.5 text-[#e86a33]" />
          <span>All-in-one · Free &amp; Private</span>
        </div>

        <h1 className="text-3xl font-semibold tracking-tight text-zinc-50 sm:text-4xl">
          Merge and organize your files,{" "}
          <span className="text-[#e86a33]">100% privately in your browser.</span>
        </h1>

        <p className="mt-3 text-sm leading-relaxed text-zinc-400">
          Combine PowerPoint, Word, and PDF files without messing up your formatting. Everything
          runs right on your computer — no uploads, no database, and automatic cleanup after every
          download.
        </p>
      </div>

      <div className="mt-7 grid gap-5 md:grid-cols-3">
        {TOOLS.map((tool) => {
          const Icon = tool.icon;

          return (
            <Link
              key={tool.href}
              href={tool.href}
              className="group flex flex-col justify-between rounded-2xl border border-zinc-800/90 bg-zinc-900/40 p-6 transition hover:border-zinc-700 hover:bg-zinc-900/75"
            >
              <div>
                <div className="flex items-center justify-between">
                  <div
                    className={`flex h-10 w-10 items-center justify-center rounded-xl ring-1 ${tool.accent}`}
                  >
                    <Icon className="h-5 w-5" />
                  </div>
                  <span className="rounded-full bg-zinc-800/80 px-2.5 py-0.5 font-mono text-[11px] text-zinc-400 ring-1 ring-zinc-700/60">
                    {tool.ext}
                  </span>
                </div>

                <h2 className="mt-5 text-base font-semibold text-zinc-100">{tool.name}</h2>
                <p className="mt-2 text-xs leading-relaxed text-zinc-400">{tool.summary}</p>

                <ul className="mt-4 space-y-1.5 border-t border-zinc-800/80 pt-4 text-[11px] text-zinc-300">
                  {tool.highlights.map((point) => (
                    <li key={point} className="flex items-start gap-2">
                      <span className="mt-1.5 h-1 w-1 shrink-0 rounded-full bg-[#e86a33]" />
                      <span>{point}</span>
                    </li>
                  ))}
                </ul>
              </div>

              <div className="mt-6 flex items-center gap-1.5 text-xs font-medium text-zinc-200 transition group-hover:text-[#e86a33]">
                <span>Open {tool.name}</span>
                <ArrowRight className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5" />
              </div>
            </Link>
          );
        })}
      </div>

      {/* Why omni-forge is different */}
      <section className="mt-8 border-t border-zinc-900 pt-6">
        <div className="mb-5">
          <h2 className="text-sm font-semibold text-zinc-100">Why omni-forge is different</h2>
          <p className="mt-1 text-xs text-zinc-500">
            Privacy isn&apos;t an optional toggle here — it&apos;s built into how every tool works.
          </p>
        </div>

        <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
          {DIFFERENCES.map((item, idx) => {
            const Icon = item.icon;
            const isTrailingFull = idx === DIFFERENCES.length - 1;
            return (
              <div
                key={item.title}
                className={
                  "rounded-xl border border-zinc-800/70 bg-zinc-900/30 p-4 " +
                  (isTrailingFull
                    ? "flex items-start gap-3 sm:col-span-2 lg:col-span-3"
                    : "")
                }
              >
                <div
                  className={
                    "flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-emerald-500/10 text-emerald-400 ring-1 ring-emerald-500/20 " +
                    (isTrailingFull ? "mt-0.5" : "mb-2.5")
                  }
                >
                  <Icon className="h-4 w-4" />
                </div>
                <div>
                  <h3 className="text-xs font-semibold text-zinc-100">{item.title}</h3>
                  <p className="mt-1 text-[11px] leading-relaxed text-zinc-400">{item.body}</p>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      <footer className="mt-10 flex flex-col items-start justify-between gap-2 border-t border-zinc-900 pt-5 text-xs text-zinc-500 sm:flex-row sm:items-center">
        <p>© 2026 omni-forge. All rights reserved.</p>
        <Link href="/privacy" className="transition hover:text-zinc-300">
          Privacy
        </Link>
      </footer>
    </main>
  );
}
