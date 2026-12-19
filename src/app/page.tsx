import Link from "next/link";
import { ArrowRight, FileStack, FileText, Presentation } from "lucide-react";

const WORKSPACES = [
  {
    href: "/docx",
    ext: ".docx",
    format: "DOCX",
    name: "Word Merger",
    icon: FileStack,
    summary:
      "Combine Word documents or select individual chapters with formatting preserved.",
    capabilities: [
      "Original colors, fonts, and spacing retained",
      "Portrait and landscape sections kept intact",
      "Numbered lists and footnotes repaired",
    ],
  },
  {
    href: "/pdf",
    ext: ".pdf",
    format: "PDF",
    name: "PDF Merger",
    icon: FileText,
    summary:
      "Merge PDFs, rearrange or rotate pages with visual previews, and preserve structure.",
    capabilities: [
      "Clickable table of contents bookmarks preserved",
      "Fillable forms kept editable or flattened",
      "Page rotation and A4 / Letter normalization",
    ],
  },
  {
    href: "/pptx",
    ext: ".pptx",
    format: "PPTX",
    name: "PowerPoint Merger",
    icon: Presentation,
    summary:
      "Combine multiple presentations and reorder individual slides across decks.",
    capabilities: [
      "Per-deck themes, colors, and layouts isolated",
      "Mismatched slide sizes scaled automatically",
      "Broken embedded images detected and repaired",
    ],
  },
];

const RUNTIME_SPECS = [
  { label: "EXECUTION", value: "Browser memory" },
  { label: "NETWORK", value: "Zero uploads" },
  { label: "CLEANUP", value: "Auto-wiped on export" },
  { label: "STORAGE", value: "None / no account" },
];

export default function OmniHubPage() {
  return (
    <main className="mx-auto flex min-h-[calc(100vh-3rem)] w-full max-w-5xl flex-col px-4 py-8 sm:px-6 sm:py-10">
      <header className="flex flex-col gap-3 border-b border-border pb-6 sm:flex-row sm:items-end sm:justify-between">
        <div>
          <h1 className="text-xl font-medium tracking-tight text-foreground">
            Document Workspace
          </h1>
          <p className="mt-1 text-sm text-muted">
            Select a format to assemble, reorder, and export files locally.
          </p>
        </div>

        <p className="font-mono text-[11px] uppercase tracking-[0.06em] text-muted tabular-nums">
          STATUS: <span className="text-foreground">READY</span>
          <span className="mx-2 text-border">|</span>
          TOOLS: <span className="text-foreground">03</span>
        </p>
      </header>

      <section
        aria-label="Document merger tools"
        className="mt-8 overflow-hidden rounded-[6px] border border-border bg-surface"
      >
        <div
          aria-hidden="true"
          className="hidden border-b border-border bg-background px-5 py-2.5 font-mono text-[11px] uppercase tracking-[0.06em] text-muted md:grid md:grid-cols-[88px_minmax(0,1.2fr)_minmax(0,1.4fr)_116px] md:gap-6"
        >
          <span>Format</span>
          <span>Tool</span>
          <span>Processing</span>
          <span className="text-right">Action</span>
        </div>

        <ul className="divide-y divide-border">
          {WORKSPACES.map((tool) => {
            const Icon = tool.icon;

            return (
              <li key={tool.href}>
                <Link
                  href={tool.href}
                  className="group grid grid-cols-1 gap-4 px-5 py-6 transition-colors hover:bg-surface-hover focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-inset focus-visible:ring-accent md:grid-cols-[88px_minmax(0,1.2fr)_minmax(0,1.4fr)_116px] md:items-center md:gap-6"
                >
                  <div className="flex items-center gap-2.5 md:flex-col md:items-start md:gap-1">
                    <span className="font-mono text-xs font-medium text-foreground">
                      {tool.ext}
                    </span>
                    <span className="font-mono text-[10px] uppercase tracking-[0.06em] text-muted">
                      {tool.format}
                    </span>
                  </div>

                  <div className="min-w-0">
                    <div className="flex items-center gap-2">
                      <Icon
                        className="h-4 w-4 shrink-0 text-muted transition-colors group-hover:text-foreground"
                        aria-hidden="true"
                      />
                      <h2 className="text-[15px] font-medium tracking-tight text-foreground">
                        {tool.name}
                      </h2>
                    </div>
                    <p className="mt-1.5 text-xs leading-relaxed text-muted">
                      {tool.summary}
                    </p>
                  </div>

                  <ul className="space-y-1 text-xs leading-5 text-muted">
                    {tool.capabilities.map((point) => (
                      <li key={point} className="flex items-baseline gap-2">
                        <span
                          aria-hidden="true"
                          className="font-mono text-[10px] text-muted"
                        >
                          -
                        </span>
                        <span>{point}</span>
                      </li>
                    ))}
                  </ul>

                  <div className="flex items-center md:justify-end">
                    <span className="inline-flex h-8 items-center justify-center gap-1.5 rounded-[4px] bg-accent px-3.5 text-xs font-medium text-accent-foreground transition-colors group-hover:bg-accent-hover">
                      <span>Open</span>
                      <ArrowRight
                        className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5"
                        aria-hidden="true"
                      />
                    </span>
                  </div>
                </Link>
              </li>
            );
          })}
        </ul>
      </section>

      <footer className="mt-6 flex flex-col gap-4 border-t border-border pt-5 sm:flex-row sm:items-center sm:justify-between">
        <dl className="flex flex-wrap items-center gap-x-5 gap-y-2 font-mono text-[11px]">
          {RUNTIME_SPECS.map((spec) => (
            <div key={spec.label} className="flex items-center gap-2">
              <dt className="tracking-[0.05em] text-muted">{spec.label}</dt>
              <dd className="text-foreground">{spec.value}</dd>
            </div>
          ))}
        </dl>

        <Link
          href="/privacy"
          className="w-fit rounded-[4px] font-mono text-[11px] uppercase tracking-[0.06em] text-muted transition-colors hover:text-foreground focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-foreground"
        >
          Privacy
        </Link>
      </footer>
    </main>
  );
}
