import type { Metadata } from "next";

export const metadata: Metadata = {
  title: "Privacy",
  description: "How omni-forge processes files locally in your browser.",
};

export default function PrivacyPage() {
  return (
    <main className="mx-auto max-w-2xl space-y-4 px-6 py-16">
      <h1 className="text-2xl font-semibold">Privacy</h1>
      <p className="text-sm leading-6 text-neutral-600">
        omni-forge runs file processing locally in your browser memory rather
        than storing your documents on an external server for processing.
      </p>
      <p className="text-sm leading-6 text-neutral-600">
        No tracking cookies or analytics scripts are added by this page.
      </p>
    </main>
  );
}
