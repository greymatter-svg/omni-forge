import type { MetadataRoute } from "next";

export default function sitemap(): MetadataRoute.Sitemap {
  const base = "https://omni-forge-nu.vercel.app";
  return [
    { url: base },
    { url: `${base}/docx` },
    { url: `${base}/pdf` },
    { url: `${base}/pptx` },
    { url: `${base}/privacy` },
  ];
}
