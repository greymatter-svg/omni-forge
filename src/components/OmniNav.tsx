"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import { FileStack, FileText, Layers, Presentation, ShieldCheck } from "lucide-react";

const NAV_ITEMS = [
  { href: "/", label: "Home", icon: Layers },
  { href: "/pptx", label: "PowerPoint", icon: Presentation },
  { href: "/docx", label: "Word", icon: FileStack },
  { href: "/pdf", label: "PDF", icon: FileText },
];

export function OmniNav() {
  const pathname = usePathname();

  return (
    <nav className="sticky top-0 z-50 flex h-12 w-full items-center justify-between border-b border-zinc-800/80 bg-[#0f0f10]/95 px-4 backdrop-blur">
      <div className="flex items-center gap-5">
        <Link
          href="/"
          className="flex items-center gap-2 text-sm font-semibold tracking-tight text-zinc-100"
        >
          <span className="flex h-6 w-6 items-center justify-center rounded-md bg-[#e86a33]/15 text-[#e86a33] ring-1 ring-[#e86a33]/35">
            <Layers className="h-3.5 w-3.5" />
          </span>
          <span>omni-forge</span>
        </Link>

        <div className="flex items-center gap-1">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active =
              item.href === "/" ? pathname === "/" : pathname.startsWith(item.href);

            return (
              <Link
                key={item.href}
                href={item.href}
                className={
                  "flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium transition " +
                  (active
                    ? "bg-zinc-800 text-zinc-50 ring-1 ring-zinc-700/80"
                    : "text-zinc-400 hover:bg-zinc-900 hover:text-zinc-200")
                }
              >
                <Icon className="h-3.5 w-3.5" />
                <span>{item.label}</span>
              </Link>
            );
          })}
        </div>
      </div>

      <div className="hidden items-center gap-1.5 text-[11px] text-emerald-400/90 sm:flex">
        <ShieldCheck className="h-3.5 w-3.5" />
        <span>Private · Stays on your device</span>
      </div>
    </nav>
  );
}