import JSZip from 'jszip';
import {
  DeckInfo,
  DiagnosticIssue,
  SlideDimensions,
  SlideInfo,
  SlideMediaAsset,
  SourceTool,
} from './types';
import {
  REL_TYPES,
  XmlDocument,
  getElementsByLocalName,
  getOfficeRelAttr,
  getRelsPathForPart,
  getZipFile,
  normalizeZipPath,
  parseRels,
  parseXml,
  resolveRelTarget,
} from './ooxml';

const STANDARD_16_9: SlideDimensions = {
  cx: 12192000,
  cy: 6858000,
  label: '16:9 Widescreen',
};

const GENERIC_ALT_PATTERN =
  /^(picture|image|graphic|rectangle|oval|shape|object|placeholder|slide|frame|icon)\s*\d*(\.[a-z0-9]+)?$/i;

const STOP_WORDS = new Set([
  'the', 'and', 'for', 'with', 'from', 'across', 'per', 'into', 'over', 'under',
  'about', 'humble', 'slide', 'slides', 'presentation', 'deck', 'overview',
  'introduction', 'conclusion', 'thank', 'you', 'our', 'your', 'their', 'this',
  'that', 'these', 'those', 'more', 'most', 'every', 'all', 'new', 'key',
  'heritage', 'genetic', 'genetics', 'scale', 'global', 'modern', 'ancient',
  'native', 'versatile', 'cultivated', 'extreme', 'resistance', 'domesticated',
  'varieties', 'variety', 'species', 'natural', 'first', 'wild', 'case', 'study',
  'formations', 'formation', 'stress', 'test', 'demo', 'sample', 'final', 'draft',
  'copy', 'merged', 'external', 'link', 'links', 'fixed', 'speaker', 'part', 'quirks',
]);

function describeDimensions(cx: number, cy: number): SlideDimensions {
  const ratio = cx / cy;
  if (Math.abs(ratio - 16 / 9) < 0.03) {
    return { cx, cy, label: '16:9 Widescreen' };
  }
  if (Math.abs(ratio - 4 / 3) < 0.03) {
    return { cx, cy, label: '4:3 Standard' };
  }
  return { cx, cy, label: `Custom (${(cx / 914400).toFixed(1)}" × ${(cy / 914400).toFixed(1)}")` };
}

async function detectSourceTool(zip: JSZip, presXmlRaw: string): Promise<SourceTool> {
  const appFile = getZipFile(zip, 'docProps/app.xml');
  if (appFile) {
    const appXml = await appFile.async('string');
    const lower = appXml.toLowerCase();
    if (lower.includes('gamma')) return 'gamma';
    if (lower.includes('canva')) return 'canva';
    if (lower.includes('google')) return 'google-slides';
    if (lower.includes('microsoft office powerpoint') || lower.includes('microsoft powerpoint')) {
      return 'powerpoint';
    }
  }

  const presLower = presXmlRaw.toLowerCase();
  if (presLower.includes('gamma')) return 'gamma';
  if (presLower.includes('canva')) return 'canva';
  return 'unknown';
}

function extractSlideTitle(slideDoc: XmlDocument, fallbackNumber: number): string {
  const spList = getElementsByLocalName(slideDoc, 'sp');
  for (const sp of spList) {
    const phList = getElementsByLocalName(sp, 'ph');
    const isTitle = phList.some((ph) => {
      const type = ph.getAttribute('type');
      return type === 'title' || type === 'ctrTitle';
    });
    if (isTitle) {
      const text = getElementsByLocalName(sp, 't')
        .map((t) => t.textContent || '')
        .join('')
        .trim();
      if (text) return text;
    }
  }

  let bestText = '';
  let bestSize = 0;
  for (const p of getElementsByLocalName(slideDoc, 'p')) {
    const lineText = getElementsByLocalName(p, 't')
      .map((t) => t.textContent || '')
      .join('')
      .trim();
    if (!lineText || lineText.length < 3) continue;
    const rPr = getElementsByLocalName(p, 'rPr')[0];
    const sz = Number(rPr?.getAttribute('sz')) || 0;
    if (sz > bestSize) {
      bestSize = sz;
      bestText = lineText;
    }
  }

  if (bestText) {
    return bestText.length > 60 ? `${bestText.slice(0, 57)}...` : bestText;
  }
  return `Slide ${fallbackNumber}`;
}

function tokenizeKeywords(text: string): string[] {
  return text
    .replace(/\.pptx$/i, '')
    .replace(/[^\w\s-]/g, ' ')
    .split(/\s+/)
    .map((w) => w.trim())
    .filter((w) => w.length > 2 && !/^(v\\d+|\\d+x\\d+|\\d+)$/i.test(w) && !STOP_WORDS.has(w.toLowerCase()));
}

function extractSlideContextQuery(slideDoc: XmlDocument, title: string, deckFileName: string): string {
  const deckTopicWords = tokenizeKeywords(deckFileName).slice(0, 2);
  const titleWords = tokenizeKeywords(title).slice(0, 2);

  const seen = new Set<string>();
  const merged: string[] = [];
  for (const word of [...titleWords, ...deckTopicWords]) {
    const lower = word.toLowerCase();
    if (seen.has(lower)) continue;
    seen.add(lower);
    merged.push(word);
    if (merged.length >= 2) break;
  }

  if (merged.length === 0) {
    const bodyText = getElementsByLocalName(slideDoc, 't')
      .map((t) => (t.textContent || '').trim())
      .join(' ');
    return tokenizeKeywords(bodyText).slice(0, 2).join(' ') || title;
  }

  return merged.join(' ');
}

function extractFonts(doc: XmlDocument): string[] {
  const fonts = new Set<string>();
  for (const tag of ['latin', 'ea', 'cs']) {
    for (const el of getElementsByLocalName(doc, tag)) {
      const typeface = (el.getAttribute('typeface') || '').trim();
      if (typeface && !typeface.startsWith('+')) {
        fonts.add(typeface);
      }
    }
  }
  return Array.from(fonts);
}

function extractPicAltTextMap(slideDoc: XmlDocument): Map<string, string> {
  const map = new Map<string, string>();
  for (const pic of getElementsByLocalName(slideDoc, 'pic')) {
    const blip = getElementsByLocalName(pic, 'blip')[0];
    if (!blip) continue;
    const rId = getOfficeRelAttr(blip, 'embed') || getOfficeRelAttr(blip, 'link');
    if (!rId) continue;

    const cNvPr = getElementsByLocalName(pic, 'cNvPr')[0];
    const descr = (cNvPr?.getAttribute('descr') || '').trim();
    const name = (cNvPr?.getAttribute('name') || '').trim();
    const label = descr && !GENERIC_ALT_PATTERN.test(descr) ? descr : name;
    if (label) {
      map.set(rId, label);
    }
  }
  return map;
}

function bytesToDataUrl(bytes: Uint8Array, path: string): string | undefined {
  if (bytes.byteLength > 1_500_000) return undefined;
  const lower = path.toLowerCase();
  const mime = lower.endsWith('.jpg') || lower.endsWith('.jpeg')
    ? 'image/jpeg'
    : lower.endsWith('.gif')
      ? 'image/gif'
      : lower.endsWith('.webp')
        ? 'image/webp'
        : lower.endsWith('.svg')
          ? 'image/svg+xml'
          : 'image/png';

  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  if (typeof btoa === 'function') {
    return `data:${mime};base64,${btoa(binary)}`;
  }
  return undefined;
}

export async function inspectDeck(
  deckId: string,
  fileName: string,
  buffer: ArrayBuffer | Uint8Array
): Promise<DeckInfo> {
  const zip = await JSZip.loadAsync(buffer);
  const deckIssues: DiagnosticIssue[] = [];

  const presFile = getZipFile(zip, 'ppt/presentation.xml');
  if (!presFile) {
    throw new Error(`Invalid PPTX "${fileName}": missing ppt/presentation.xml`);
  }

  const presXmlText = await presFile.async('string');
  const presDoc = parseXml(presXmlText, `${fileName}: ppt/presentation.xml`);
  const sourceTool = await detectSourceTool(zip, presXmlText);

  const sldSzEl = getElementsByLocalName(presDoc, 'sldSz')[0];
  const dimensions = sldSzEl
    ? describeDimensions(
        Number(sldSzEl.getAttribute('cx')) || STANDARD_16_9.cx,
        Number(sldSzEl.getAttribute('cy')) || STANDARD_16_9.cy
      )
    : STANDARD_16_9;

  const presRelsFile = getZipFile(zip, 'ppt/_rels/presentation.xml.rels');
  if (!presRelsFile) {
    throw new Error(`Invalid PPTX "${fileName}": missing ppt/_rels/presentation.xml.rels`);
  }
  const presRels = parseRels(await presRelsFile.async('string'));
  const presRelMap = new Map(presRels.map((r) => [r.id, r]));

  const sldIdNodes = getElementsByLocalName(presDoc, 'sldId');
  const slides: SlideInfo[] = [];
  const allDeckFonts = new Set<string>();
  const mediaAssets: SlideMediaAsset[] = [];

  for (let idx = 0; idx < sldIdNodes.length; idx++) {
    const sldIdEl = sldIdNodes[idx];
    const numericId = Number(sldIdEl.getAttribute('id')) || 256 + idx;
    const rId = getOfficeRelAttr(sldIdEl, 'id');

    const rel = presRelMap.get(rId);
    if (!rel) {
      deckIssues.push({
        severity: 'warning',
        code: 'BROKEN_REL',
        message: `Slide entry #${idx + 1} references missing relationship "${rId}".`,
        slideNumber: idx + 1,
      });
      continue;
    }

    if (rel.target.startsWith('/')) {
      deckIssues.push({
        severity: 'fixed',
        code: 'LEADING_SLASH_PATH',
        message: `Normalized leading-slash target "${rel.target}" in presentation.xml.rels.`,
        slideNumber: idx + 1,
      });
    }

    const slidePath = normalizeZipPath(resolveRelTarget('ppt/presentation.xml', rel.target));
    const slideFile = getZipFile(zip, slidePath);
    if (!slideFile) {
      deckIssues.push({
        severity: 'warning',
        code: 'BROKEN_REL',
        message: `Slide file "${slidePath}" referenced in presentation.xml does not exist in archive.`,
        slideNumber: idx + 1,
      });
      continue;
    }

    const slideIndex = slides.length;
    const slideNumber = slideIndex + 1;
    const slideDoc = parseXml(await slideFile.async('string'), `${fileName}: ${slidePath}`);
    const title = extractSlideTitle(slideDoc, slideNumber);
    const contextQuery = extractSlideContextQuery(slideDoc, title, fileName);
    const slideFonts = extractFonts(slideDoc);
    slideFonts.forEach((f) => allDeckFonts.add(f));
    const altTextMap = extractPicAltTextMap(slideDoc);

    const slideIssues: DiagnosticIssue[] = [];
    let hasNotes = false;
    let hasCharts = false;
    let hasSmartArt = false;

    const slideRelsFile = getZipFile(zip, getRelsPathForPart(slidePath));
    if (slideRelsFile) {
      const slideRels = parseRels(await slideRelsFile.async('string'));
      for (const sRel of slideRels) {
        if (sRel.targetMode === 'External') {
          if (sRel.type === REL_TYPES.IMAGE && /^https?:\/\//i.test(sRel.target)) {
            const altText =
              altTextMap.get(sRel.id) || sRel.target.split('/').pop() || 'External Image';
            const suggestedQuery =
              altText && !GENERIC_ALT_PATTERN.test(altText)
                ? altText
                : contextQuery || title;

            mediaAssets.push({
              deckId,
              slideIndex,
              slideNumber,
              mediaPath: sRel.target,
              relId: sRel.id,
              altText,
              suggestedQuery,
              byteSize: 0,
              isLikelyPlaceholder: true,
            });
          }
          continue;
        }

        if (sRel.target.startsWith('/')) {
          slideIssues.push({
            severity: 'fixed',
            code: 'LEADING_SLASH_PATH',
            message: `Leading slash in slide relationship target "${sRel.target}".`,
            slideNumber,
          });
        }

        const resolved = resolveRelTarget(slidePath, sRel.target);
        const targetZipObj = getZipFile(zip, resolved);

        if (!targetZipObj) {
          const isOrphanedMeta =
            sRel.type === REL_TYPES.COMMENTS ||
            sRel.type === REL_TYPES.COMMENT_AUTHORS ||
            sRel.type === REL_TYPES.NOTES_SLIDE;

          slideIssues.push({
            severity: 'fixed',
            code: isOrphanedMeta ? 'ORPHANED_META' : 'BROKEN_REL',
            message: `Missing relationship target "${resolved}" (${sRel.id}) will be stripped during merge.`,
            slideNumber,
          });
          continue;
        }

        if (sRel.type === REL_TYPES.NOTES_SLIDE) hasNotes = true;
        if (sRel.type === REL_TYPES.CHART) hasCharts = true;
        if (sRel.type === REL_TYPES.DIAGRAM_DATA) hasSmartArt = true;

        if (sRel.type === REL_TYPES.IMAGE) {
          const imgBytes = await targetZipObj.async('uint8array');
          const isSvg = resolved.toLowerCase().endsWith('.svg');
          const altText = altTextMap.get(sRel.id) || resolved.split('/').pop() || 'Slide Image';
          const suggestedQuery =
            altText && !GENERIC_ALT_PATTERN.test(altText)
              ? altText
              : contextQuery || title;

          mediaAssets.push({
            deckId,
            slideIndex,
            slideNumber,
            mediaPath: resolved,
            relId: sRel.id,
            altText,
            suggestedQuery,
            byteSize: imgBytes.byteLength,
            isLikelyPlaceholder: !isSvg && imgBytes.byteLength < 15000,
            previewDataUrl: bytesToDataUrl(imgBytes, resolved),
          });
        }

        if (resolved.toLowerCase().endsWith('.webp')) {
          slideIssues.push({
            severity: 'warning',
            code: 'WEBP_MEDIA',
            message: `WebP image "${resolved}" detected (incompatible with older desktop PowerPoint).`,
            slideNumber,
          });
        }
      }
    }

    slides.push({
      deckId,
      slideIndex,
      slideNumber,
      partPath: slidePath,
      sldId: numericId,
      title,
      fonts: slideFonts,
      hasNotes,
      hasCharts,
      hasSmartArt,
      issues: slideIssues,
    });
  }

  return {
    id: deckId,
    fileName,
    sourceTool,
    dimensions,
    slides,
    fonts: Array.from(allDeckFonts),
    mediaAssets,
    issues: deckIssues,
  };
}

