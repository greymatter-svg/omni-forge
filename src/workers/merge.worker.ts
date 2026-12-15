import JSZip from 'jszip';
import { inspectDeck } from '../engine/inspector';
import { detectImageKind } from '../engine/media';
import { DeckInput, mergeDecks } from '../engine/merger';
import { getZipFile } from '../engine/ooxml';
import { DeckInfo, MergeOptions, MergeReport, SelectedSlideRef } from '../engine/types';

export type WorkerRequest =
  | {
      type: 'INSPECT_DECK';
      requestId: string;
      deckId: string;
      fileName: string;
      buffer: ArrayBuffer;
      apiOrigin?: string;
    }
  | {
      type: 'MERGE_DECKS';
      requestId: string;
      decks: Array<{ id: string; fileName: string; buffer: ArrayBuffer }>;
      selectedSlides: SelectedSlideRef[];
      options: Omit<MergeOptions, 'webpToPng' | 'mediaOverrides'>;
      mediaOverrides?: Record<string, ArrayBuffer>;
    };

export type WorkerResponse =
  | {
      type: 'INSPECT_RESULT';
      requestId: string;
      deckInfo: DeckInfo;
    }
  | {
      type: 'MERGE_RESULT';
      requestId: string;
      buffer: ArrayBuffer;
      report: MergeReport;
    }
  | {
      type: 'ERROR';
      requestId: string;
      error: string;
    };

async function analyzeImageAsset(
  bytes: Uint8Array
): Promise<{ isBroken: boolean; width?: number; height?: number }> {
  if (typeof createImageBitmap === 'undefined' || typeof OffscreenCanvas === 'undefined') {
    return { isBroken: bytes.byteLength < 15000 };
  }

  try {
    const normalized = new Uint8Array(bytes);
    const bitmap = await createImageBitmap(new Blob([normalized]));
    const origW = bitmap.width;
    const origH = bitmap.height;

    if (origW <= 128 && origH <= 128) {
      bitmap.close();
      return { isBroken: false, width: origW, height: origH };
    }

    const sampleW = Math.min(origW, 160);
    const sampleH = Math.min(origH, 160);
    const canvas = new OffscreenCanvas(sampleW, sampleH);
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      bitmap.close();
      return { isBroken: false, width: origW, height: origH };
    }

    ctx.drawImage(bitmap, 0, 0, sampleW, sampleH);
    bitmap.close();

    const { data } = ctx.getImageData(0, 0, sampleW, sampleH);
    const totalPixels = sampleW * sampleH;
    let transparentPixels = 0;
    let opaquePixels = 0;
    const colorCounts = new Map<number, number>();
    let maxColorCount = 0;

    for (let i = 0; i < data.length; i += 4) {
      const a = data[i + 3];
      if (a < 20) {
        transparentPixels++;
        continue;
      }
      opaquePixels++;
      const quantized = ((data[i] >> 3) << 10) | ((data[i + 1] >> 3) << 5) | (data[i + 2] >> 3);
      const next = (colorCounts.get(quantized) || 0) + 1;
      colorCounts.set(quantized, next);
      if (next > maxColorCount) maxColorCount = next;
    }

    const transparentRatio = transparentPixels / totalPixels;
    const dominantOpaqueRatio = opaquePixels > 0 ? maxColorCount / opaquePixels : 1;

    if (transparentRatio >= 0.85) {
      return { isBroken: true, width: origW, height: origH };
    }
    if (dominantOpaqueRatio >= 0.995) {
      return { isBroken: false, width: origW, height: origH };
    }
    if (origW >= 200 && origH >= 150 && dominantOpaqueRatio >= 0.9) {
      return { isBroken: true, width: origW, height: origH };
    }

    return { isBroken: false, width: origW, height: origH };
  } catch {
    return { isBroken: bytes.byteLength < 15000 };
  }
}

async function checkExternalAsset(
  url: string,
  apiOrigin?: string
): Promise<{ reachable: boolean; byteSize: number; previewUrl?: string }> {
  const origin =
    apiOrigin && apiOrigin !== 'null'
      ? apiOrigin.replace(/\/+$/, '')
      : typeof globalThis !== 'undefined' &&
          'location' in globalThis &&
          globalThis.location?.origin &&
          globalThis.location.origin !== 'null'
        ? globalThis.location.origin.replace(/\/+$/, '')
        : '';

  if (!origin) return { reachable: false, byteSize: 0 };

  try {
    const proxyUrl = `${origin}/api/proxy-image?url=${encodeURIComponent(url)}`;
    const res = await fetch(proxyUrl);
    if (!res.ok) return { reachable: false, byteSize: 0 };
    const bytes = new Uint8Array(await res.arrayBuffer());
    if (bytes.byteLength === 0 || detectImageKind(bytes) === 'html') {
      return { reachable: false, byteSize: 0 };
    }
    return { reachable: true, byteSize: bytes.byteLength, previewUrl: proxyUrl };
  } catch {
    return { reachable: false, byteSize: 0 };
  }
}

async function refineDeckMediaFlags(
  deckInfo: DeckInfo,
  buffer: ArrayBuffer,
  apiOrigin?: string
): Promise<DeckInfo> {
  if (deckInfo.mediaAssets.length === 0) return deckInfo;
  const zip = await JSZip.loadAsync(buffer);

  const refinedAssets = await Promise.all(
    deckInfo.mediaAssets.map(async (asset) => {
      if (/^https?:\/\//i.test(asset.mediaPath)) {
        const extCheck = await checkExternalAsset(asset.mediaPath, apiOrigin);
        return {
          ...asset,
          byteSize: extCheck.byteSize,
          isLikelyPlaceholder: !extCheck.reachable,
          previewDataUrl: extCheck.previewUrl,
        };
      }
      if (asset.mediaPath.toLowerCase().endsWith('.svg')) {
        return { ...asset, isLikelyPlaceholder: false };
      }
      const file = getZipFile(zip, asset.mediaPath);
      if (!file) return asset;
      const bytes = await file.async('uint8array');
      const analysis = await analyzeImageAsset(bytes);
      return {
        ...asset,
        width: analysis.width,
        height: analysis.height,
        isLikelyPlaceholder: analysis.isBroken,
      };
    })
  );

  return { ...deckInfo, mediaAssets: refinedAssets };
}

async function transcodeToPng(bytes: Uint8Array): Promise<Uint8Array> {
  if (typeof createImageBitmap === 'undefined' || typeof OffscreenCanvas === 'undefined') {
    return bytes;
  }
  try {
    const kind = detectImageKind(bytes);
    const mime =
      kind === 'svg'
        ? 'image/svg+xml'
        : kind === 'avif'
          ? 'image/avif'
          : 'image/webp';
    const normalized = new Uint8Array(bytes);
    const blob = new Blob([normalized], { type: mime });
    const bitmap = await createImageBitmap(blob);
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
    const ctx = canvas.getContext('2d');
    if (!ctx) return bytes;
    ctx.drawImage(bitmap, 0, 0);
    bitmap.close();
    const outBlob = await canvas.convertToBlob({ type: 'image/png' });
    return new Uint8Array(await outBlob.arrayBuffer());
  } catch {
    return bytes;
  }
}

const workerScope = self as unknown as {
  onmessage: ((ev: MessageEvent<WorkerRequest>) => void) | null;
  postMessage: (msg: WorkerResponse, transfer?: Transferable[]) => void;
};

workerScope.onmessage = async (event: MessageEvent<WorkerRequest>) => {
  const msg = event.data;

  try {
    if (msg.type === 'INSPECT_DECK') {
      const rawInfo = await inspectDeck(msg.deckId, msg.fileName, msg.buffer);
      const deckInfo = await refineDeckMediaFlags(rawInfo, msg.buffer, msg.apiOrigin);
      workerScope.postMessage({
        type: 'INSPECT_RESULT',
        requestId: msg.requestId,
        deckInfo,
      });
      return;
    }

    if (msg.type === 'MERGE_DECKS') {
      const inputs: DeckInput[] = msg.decks.map((d) => ({
        id: d.id,
        fileName: d.fileName,
        buffer: d.buffer,
      }));

      const decodedOverrides: Record<string, Uint8Array> = {};
      if (msg.mediaOverrides) {
        for (const [key, ab] of Object.entries(msg.mediaOverrides)) {
          decodedOverrides[key] = new Uint8Array(ab);
        }
      }

      const { buffer, report } = await mergeDecks(inputs, msg.selectedSlides, {
        ...msg.options,
        mediaOverrides: decodedOverrides,
        webpToPng: transcodeToPng,
      });

      const transferableBuffer = buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength
      ) as ArrayBuffer;

      workerScope.postMessage(
        {
          type: 'MERGE_RESULT',
          requestId: msg.requestId,
          buffer: transferableBuffer,
          report,
        },
        [transferableBuffer]
      );
    }
  } catch (err) {
    workerScope.postMessage({
      type: 'ERROR',
      requestId: msg.requestId,
      error: err instanceof Error ? err.message : String(err),
    });
  }
};
