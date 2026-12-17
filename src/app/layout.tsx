import type { Metadata } from "next";
import { Inter, JetBrains_Mono } from "next/font/google";
import { OmniNav } from "@/components/OmniNav";
import "./globals.css";

const inter = Inter({
  subsets: ["latin"],
  display: "swap",
  variable: "--font-inter",
});

const jetbrainsMono = JetBrains_Mono({
  subsets: ["latin"],
  display: "swap",
  variable: "--font-jetbrains-mono",
});

export const metadata: Metadata = {
  metadataBase: new URL("https://omni-forge-nu.vercel.app"),
  title: "omni-forge â€” Merge PowerPoint, Word & PDF Files Privately",
  description:
    "Combine and reorder PowerPoint, Word, and PDF files right in your browser without losing your formatting or uploading your files.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en" className="dark">
      <body
        className={`${inter.variable} ${jetbrainsMono.variable} ${inter.className} min-h-screen bg-[#0f0f10] text-zinc-100 antialiased selection:bg-[#e86a33]/30 selection:text-white`}
      >
        <OmniNav />
        {children}
      </body>
    </html>
  );
}