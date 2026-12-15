"use client";

export async function renderPdfThumbnails(
  docId: string,
  bytes: Uint8Array,
  onThumbnail: (pageId: string, dataUrl: string) => void,
  signal?: AbortSignal,
): Promise<void> {
  if (typeof window === "undefined") return;

  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";

  const loadingTask = pdfjs.getDocument({ data: bytes.slice() });

  try {
    const pdf = await loadingTask.promise;
    const total = pdf.numPages;

    for (let pageNum = 1; pageNum <= total; pageNum++) {
      if (signal?.aborted) break;

      const page = await pdf.getPage(pageNum);
      const baseViewport = page.getViewport({ scale: 1 });
      const targetWidth = 240;
      const scale = Math.min(1.5, targetWidth / Math.max(baseViewport.width, 1));
      const viewport = page.getViewport({ scale });

      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.floor(viewport.width));
      canvas.height = Math.max(1, Math.floor(viewport.height));

      const ctx = canvas.getContext("2d");
      if (ctx) {
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        const renderParams = {
          canvas,
          canvasContext: ctx,
          viewport,
        } as unknown as Parameters<typeof page.render>[0];

        await page.render(renderParams).promise;

        if (!signal?.aborted) {
          const dataUrl = canvas.toDataURL("image/jpeg", 0.78);
          onThumbnail(`${docId}::p-${pageNum - 1}`, dataUrl);
        }
      }

      page.cleanup();
      canvas.width = 0;
      canvas.height = 0;
    }
  } finally {
    await loadingTask.destroy();
  }
}