async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const normalized = new Uint8Array(bytes);
  const digest = await globalThis.crypto.subtle.digest('SHA-256', normalized);
  return Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

export function detectImageKind(bytes: Uint8Array): 'png' | 'jpg' | 'gif' | 'webp' | 'avif' | 'svg' | 'html' | 'unknown' {
  if (bytes.length >= 4 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return 'png';
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return 'jpg';
  }
  if (bytes.length >= 4 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) {
    return 'gif';
  }
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
    bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50
  ) {
    return 'webp';
  }
  if (
    bytes.length >= 12 &&
    bytes[4] === 0x66 && bytes[5] === 0x74 && bytes[6] === 0x79 && bytes[7] === 0x70
  ) {
    return 'avif';
  }
  const head = new TextDecoder().decode(bytes.slice(0, 128)).trim().toLowerCase();
  if (head.startsWith('<svg') || (head.startsWith('<?xml') && head.includes('<svg'))) {
    return 'svg';
  }
  if (head.startsWith('<!doctype html') || head.startsWith('<html')) {
    return 'html';
  }
  return 'unknown';
}

export class MediaStore {
  private hashToPath = new Map<string, string>();
  private files = new Map<string, Uint8Array>();
  private counter = 1;

  public dedupedCount = 0;
  public savedBytes = 0;
  public transcodedWebpCount = 0;

  async addMedia(
    originalPath: string,
    rawBytes: Uint8Array,
    options: {
      dedupe: boolean;
      webpToPng?: (bytes: Uint8Array) => Promise<Uint8Array>;
    }
  ): Promise<{ targetZipPath: string; ext: string }> {
    let bytes = rawBytes;
    const dotIdx = originalPath.lastIndexOf('.');
    let ext = dotIdx !== -1 ? originalPath.slice(dotIdx + 1).toLowerCase() : 'bin';
    const actualKind = detectImageKind(bytes);

    // Transcode WebP/AVIF to PNG (even if mislabeled as .png/.jpg), but preserve native SVG vectors for asvg:svgBlip
    if ((ext === 'webp' || actualKind === 'webp' || actualKind === 'avif') && options.webpToPng) {
      const converted = await options.webpToPng(bytes);
      if (converted !== bytes) {
        bytes = converted;
        ext = 'png';
        this.transcodedWebpCount++;
      }
    } else if (actualKind === 'svg') {
      ext = 'svg';
    } else if (actualKind === 'png' || actualKind === 'jpg' || actualKind === 'gif') {
      ext = actualKind;
    }

    const hash = await sha256Hex(bytes);

    if (options.dedupe && this.hashToPath.has(hash)) {
      this.dedupedCount++;
      this.savedBytes += bytes.byteLength;
      const existing = this.hashToPath.get(hash)!;
      const existingExt = existing.slice(existing.lastIndexOf('.') + 1).toLowerCase();
      return { targetZipPath: existing, ext: existingExt };
    }

    const targetZipPath = `ppt/media/media${this.counter++}.${ext}`;
    this.hashToPath.set(hash, targetZipPath);
    this.files.set(targetZipPath, bytes);
    return { targetZipPath, ext };
  }

  entries(): IterableIterator<[string, Uint8Array]> {
    return this.files.entries();
  }
}
