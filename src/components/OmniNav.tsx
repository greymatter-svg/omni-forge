"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import { FileStack, FileText, Layers, Presentation } from "lucide-react";

const NAV_ITEMS = [
  { href: "/", label: "Workspace", icon: Layers, mono: false },
  { href: "/docx", label: "DOCX", icon: FileStack, mono: true },
  { href: "/pdf", label: "PDF", icon: FileText, mono: true },
  { href: "/pptx", label: "PPTX", icon: Presentation, mono: true },
];

export function OmniNav() {
  const pathname = usePathname();

  return (
    <header className="sticky top-0 z-50 h-12 w-full border-b border-border bg-background">
      <nav
        aria-label="Primary"
        className="mx-auto flex h-full w-full items-center justify-between px-4 sm:px-6"
      >
        <div className="flex items-center gap-4">
          <Link
            href="/"
            className="flex items-center gap-2 rounded-[4px] py-1 text-sm font-medium tracking-tight text-foreground transition-colors hover:text-foreground/80 focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-foreground"
          >
            <span className="flex h-6 w-6 items-center justify-center rounded-[4px] border border-border bg-surface text-foreground">
              <Layers className="h-3.5 w-3.5" aria-hidden="true" />
            </span>
            <span>omni-forge</span>
          </Link>

          <span className="h-4 w-px bg-border" aria-hidden="true" />

          <div className="flex items-center gap-1">
            {NAV_ITEMS.map((item) => {
              const Icon = item.icon;
              const active =
                item.href === "/" ? pathname === "/" : pathname.startsWith(item.href);

              return (
                <Link
                  key={item.href}
                  href={item.href}
                  aria-current={active ? "page" : undefined}
                  className={
                    "flex items-center gap-1.5 rounded-[4px] border px-2.5 py-1 transition-colors focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-foreground " +
                    (item.mono
                      ? "font-mono text-[11px] font-medium tracking-[0.04em] "
                      : "text-xs font-medium ") +
                    (active
                      ? "border-border bg-surface text-foreground"
                      : "border-transparent text-muted hover:border-border hover:bg-surface hover:text-foreground")
                  }
                >
                  <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>{item.label}</span>
                </Link>
              );
            })}
          </div>
        </div>

        <Link
          href="/privacy"
          className="hidden rounded-[4px] px-1.5 py-1 font-mono text-[11px] uppercase tracking-[0.06em] text-muted transition-colors hover:text-foreground focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-foreground sm:inline-flex"
        >
          Local / No Upload
        </Link>
      </nav>
    </header>
  );
}
