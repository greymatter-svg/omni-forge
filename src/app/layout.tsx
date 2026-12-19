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
  title: "omni-forge — Local Word, PDF & PowerPoint Merger",
  description:
    "Combine and reorder Word, PDF, and PowerPoint files locally in browser memory with formatting preserved and zero uploads.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html
      lang="en"
      className={`dark ${inter.variable} ${jetbrainsMono.variable}`}
    >
      <body className="min-h-screen bg-background font-sans text-foreground antialiased">
        <OmniNav />
        {children}
      </body>
    </html>
  );
}
