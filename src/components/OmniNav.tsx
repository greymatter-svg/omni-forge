"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import { Home, Layers, ShieldCheck } from "lucide-react";

export function OmniNav() {
  const pathname = usePathname();
  const showHomeLink =
    pathname.startsWith("/pptx") ||
    pathname.startsWith("/docx") ||
    pathname.startsWith("/pdf");

  return (
    <nav className="sticky top-0 z-50 flex h-12 w-full items-center justify-between border-b border-zinc-800/80 bg-[#0f0f10]/95 px-4 backdrop-blur">
      <div className="flex items-center gap-4">
        <Link
          href="/"
          className="flex items-center gap-2 text-sm font-semibold tracking-tight text-zinc-100"
        >
          <span className="flex h-6 w-6 items-center justify-center rounded-md bg-[#e86a33]/15 text-[#e86a33] ring-1 ring-[#e86a33]/35">
            <Layers className="h-3.5 w-3.5" />
          </span>
          <span>omni-forge</span>
        </Link>

        {showHomeLink && (
          <Link
            href="/"
            className="flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium text-zinc-400 transition hover:bg-zinc-900 hover:text-zinc-200"
          >
            <Home className="h-3.5 w-3.5" />
            <span>Home</span>
          </Link>
        )}
      </div>

      <div className="hidden items-center gap-1.5 text-[11px] text-emerald-400/90 sm:flex">
        <ShieldCheck className="h-3.5 w-3.5" />
        <span>Private · Stays on your device</span>
      </div>
    </nav>
  );
}
