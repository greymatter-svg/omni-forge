import JSZip from 'jszip';
import {
  DiagnosticIssue,
  FontMapping,
  MasterMode,
  SlideDimensions,
} from './types';
import {
  NS,
  OoxmlRelationship,
  REL_TYPES,
  XmlDocument,
  XmlElement,
  getElementsByLocalName,
  getOfficeRelAttr,
  getRelsPathForPart,
  getZipFile,
  makeRelativeTarget,
  normalizeZipPath,
  parseRels,
  parseXml,
  resolveRelTarget,
  serializeRels,
  serializeXml,
} from './ooxml';
import { MediaStore, detectImageKind } from './media';
import { scaleSlideDocument } from './scaler';

export interface ClonedSlideResult {
  slidePath: string;
  sldId: number;
  scaled: boolean;
}

export interface ClonedMasterResult {
  masterPath: string;
  masterId: number;
}

interface PendingHyperlink {
  slideOutputPath: string;
  relId: string;
  sourceDeckId: string;
  sourceTargetSlidePath: string;
}

const BINARY_EXTS = new Set([
  'png', 'jpg', 'jpeg', 'gif', 'bmp', 'svg', 'webp', 'emf', 'wmf', 'tiff', 'tif', 'ico',
  'mp4', 'mov', 'avi', 'wmv', 'mp3', 'wav', 'm4a', 'ogg', 'webm',
  'xlsx', 'xls', 'xlsm', 'bin', 'vml', 'ole',
]);

function isBinaryPart(path: string, relType: string): boolean {
  if (
    relType === REL_TYPES.IMAGE ||
    relType === REL_TYPES.MEDIA ||
    relType === REL_TYPES.PACKAGE
  ) {
    return true;
  }
  const dot = path.lastIndexOf('.');
  const ext = dot !== -1 ? path.slice(dot + 1).toLowerCase() : '';
  return BINARY_EXTS.has(ext);
}

function applyFontMappings(doc: XmlDocument, mappings: FontMapping[]): boolean {
  if (mappings.length === 0) return false;
  const map = new Map(mappings.map((m) => [m.from.trim().toLowerCase(), m.to.trim()]));
  let changed = false;

  for (const tag of ['latin', 'ea', 'cs']) {
    for (const el of getElementsByLocalName(doc, tag)) {
      const current = (el.getAttribute('typeface') || '').trim();
      const replacement = map.get(current.toLowerCase());
      if (replacement) {
        el.setAttribute('typeface', replacement);
        changed = true;
      }
    }
  }
  return changed;
}

function upgradeBlipLinkToEmbed(doc: XmlDocument, relId: string): boolean {
  let mutated = false;
  for (const blip of getElementsByLocalName(doc, 'blip')) {
    if (getOfficeRelAttr(blip, 'link') !== relId) continue;

    if (blip.attributes) {
      const toRemove: string[] = [];
      for (let i = 0; i < blip.attributes.length; i++) {
        const attr = blip.attributes[i];
        const local = attr?.localName || attr?.name.split(':').pop();
        if (local === 'link') {
          toRemove.push(attr.name);
        }
      }
      for (const attrName of toRemove) {
        blip.removeAttribute(attrName);
      }
    }

    if (!doc.documentElement?.getAttribute('xmlns:r')) {
      doc.documentElement?.setAttribute('xmlns:r', NS.OFFICE_REL);
    }
    blip.setAttributeNS(NS.OFFICE_REL, 'r:embed', relId);
    mutated = true;
  }
  return mutated;
}

function removeDeadRelationshipReferences(doc: XmlDocument, removedRelIds: Set<string>): boolean {
  if (removedRelIds.size === 0) return false;
  const all = doc.getElementsByTagName('*');
  const toRemove: XmlElement[] = [];

  for (let i = 0; i < all.length; i++) {
    const el = all[i] as XmlElement;
    const rId =
      getOfficeRelAttr(el, 'id') ||
      getOfficeRelAttr(el, 'embed') ||
      getOfficeRelAttr(el, 'link');

    if (rId && removedRelIds.has(rId) && el.parentNode) {
      toRemove.push(el);
    }
  }

  for (const el of toRemove) {
    el.parentNode?.removeChild(el);
  }
  return toRemove.length > 0;
}

function resolveApiOrigin(explicitOrigin?: string): string {
  if (explicitOrigin && explicitOrigin !== 'null' && /^https?:\/\//i.test(explicitOrigin)) {
    return explicitOrigin.replace(/\/+$/, '');
  }
  if (
    typeof globalThis !== 'undefined' &&
    'location' in globalThis &&
    globalThis.location?.origin &&
    globalThis.location.origin !== 'null'
  ) {
    return globalThis.location.origin.replace(/\/+$/, '');
  }
  return '';
}

async function fetchExternalImageBytes(
  url: string,
  explicitOrigin?: string
): Promise<Uint8Array | null> {
  if (typeof fetch !== 'function') return null;

  const origin = resolveApiOrigin(explicitOrigin);
  if (origin) {
    try {
      const proxied = await fetch(
        `${origin}/api/proxy-image?url=${encodeURIComponent(url)}`
      );
      if (proxied.ok) {
        const bytes = new Uint8Array(await proxied.arrayBuffer());
        if (bytes.byteLength > 0 && detectImageKind(bytes) !== 'html') {
          return bytes;
        }
      }
    } catch {
      // Fall through to direct fetch
    }
  }

  try {
    const direct = await fetch(url);
    if (direct.ok) {
      const bytes = new Uint8Array(await direct.arrayBuffer());
      if (bytes.byteLength > 0 && detectImageKind(bytes) !== 'html') {
        return bytes;
      }
    }
  } catch {
    // Blocked or dead URL
  }

  return null;
}

export class GraphCloner {
  private outputFiles = new Map<string, string | Uint8Array>();
  private sharedPartCache = new Map<string, string>();
  private sourceSlideToOutputSlide = new Map<string, string>();
  private pendingHyperlinks: PendingHyperlink[] = [];

  private nextSlideNum = 1;
  private nextSlideId = 256;
  private nextMasterId = 2147483648;
  private nextLayoutId = 2147484648;
  private nextNotesMasterId = 2147494648;
  private partCounter = 1;

  private clonedMasters: ClonedMasterResult[] = [];
  private clonedNotesMasters: ClonedMasterResult[] = [];
  private firstClonedLayoutPath: string | null = null;

  public issues: DiagnosticIssue[] = [];

  constructor(
    private mediaStore: MediaStore,
    private targetDims: SlideDimensions,
    private masterMode: MasterMode,
    private fontMappings: FontMapping[],
    private dedupeMedia: boolean,
    private mediaOverrides: Record<string, Uint8Array> = {},
    private webpToPng?: (bytes: Uint8Array) => Promise<Uint8Array>,
    private apiOrigin?: string
  ) {}

  private lookupOverride(deckId: string, resolvedTarget: string): Uint8Array | undefined {
    const exactKey = `${deckId}::${resolvedTarget}`;
    const exact = this.mediaOverrides[exactKey];
    if (exact && exact.byteLength > 0) return exact;

    const lowerKey = exactKey.toLowerCase();
    for (const [k, v] of Object.entries(this.mediaOverrides)) {
      if (k.toLowerCase() === lowerKey && v && v.byteLength > 0) {
        return v;
      }
    }
    return undefined;
  }

  async cloneSlide(
    deckId: string,
    deckIdx: number,
    srcZip: JSZip,
    srcSlidePath: string,
    srcDims: SlideDimensions
  ): Promise<ClonedSlideResult> {
    const outSlideNum = this.nextSlideNum++;
    const outSlidePath = `ppt/slides/slide${outSlideNum}.xml`;
    const sldId = this.nextSlideId++;

    const normSrcSlidePath = normalizeZipPath(srcSlidePath);
    if (!this.sourceSlideToOutputSlide.has(`${deckId}::${normSrcSlidePath}`)) {
      this.sourceSlideToOutputSlide.set(`${deckId}::${normSrcSlidePath}`, outSlidePath);
    }

    const slideFile = getZipFile(srcZip, normSrcSlidePath);
    if (!slideFile) {
      throw new Error(`Missing source slide XML: ${normSrcSlidePath}`);
    }

    const rawSlideXml = await slideFile.async('string');
    const slideDoc = parseXml(rawSlideXml, normSrcSlidePath);
    const scaled = scaleSlideDocument(slideDoc, srcDims, this.targetDims);
    const fontsChanged = applyFontMappings(slideDoc, this.fontMappings);

    const { outRels, domMutated } = await this.cloneRelationshipsForPart(
      deckId,
      deckIdx,
      srcZip,
      normSrcSlidePath,
      outSlidePath,
      slideDoc,
      outSlideNum,
      false,
      outSlidePath
    );

    const finalXml = scaled || fontsChanged || domMutated ? serializeXml(slideDoc) : rawSlideXml;
    this.outputFiles.set(outSlidePath, finalXml);
    if (outRels.length > 0) {
      this.outputFiles.set(getRelsPathForPart(outSlidePath), serializeRels(outRels));
    }

    return { slidePath: outSlidePath, sldId, scaled };
  }

  private allocateDestinationPath(deckIdx: number, srcPath: string, relType: string, slideNum?: number): string {
    const id = this.partCounter++;
    if (relType === REL_TYPES.SLIDE_LAYOUT) {
      return `ppt/slideLayouts/d${deckIdx}_layout${id}.xml`;
    }
    if (relType === REL_TYPES.SLIDE_MASTER) {
      return `ppt/slideMasters/d${deckIdx}_master${id}.xml`;
    }
    if (relType === REL_TYPES.THEME) {
      return `ppt/theme/d${deckIdx}_theme${id}.xml`;
    }
    if (relType === REL_TYPES.CHART) {
      return `ppt/charts/d${deckIdx}_chart${id}.xml`;
    }
    if (relType === REL_TYPES.CHART_COLORS) {
      return `ppt/charts/d${deckIdx}_colors${id}.xml`;
    }
    if (relType === REL_TYPES.CHART_STYLE) {
      return `ppt/charts/d${deckIdx}_style${id}.xml`;
    }
    if (relType === REL_TYPES.NOTES_SLIDE) {
      return `ppt/notesSlides/notesSlide${slideNum ?? id}.xml`;
    }
    if (relType === REL_TYPES.NOTES_MASTER) {
      return 'ppt/notesMasters/notesMaster1.xml';
    }
    if (srcPath.toLowerCase().includes('tags/')) {
      return `ppt/tags/d${deckIdx}_tag${id}.xml`;
    }
    if (srcPath.toLowerCase().includes('diagrams/')) {
      return `ppt/diagrams/d${deckIdx}_diag${id}.xml`;
    }
    return `ppt/misc/d${deckIdx}_part${id}.xml`;
  }

  private async cloneSharedXmlPart(
    deckId: string,
    deckIdx: number,
    srcZip: JSZip,
    srcPartPath: string,
    relType: string,
    slideNum?: number,
    ownerSlideOutputPath?: string
  ): Promise<string> {
    const normSrc = normalizeZipPath(srcPartPath);
    // ECMA-376 CT_NotesMasterIdList allows at most ONE notesMasterId per presentation.
    const cacheKey =
      relType === REL_TYPES.NOTES_MASTER
        ? '__GLOBAL_NOTES_MASTER__'
        : `${deckId}::${normSrc}`;

    const isPerSlidePart = relType === REL_TYPES.NOTES_SLIDE;
    if (!isPerSlidePart && this.sharedPartCache.has(cacheKey)) {
      return this.sharedPartCache.get(cacheKey)!;
    }

    const srcFile = getZipFile(srcZip, normSrc);
    if (!srcFile) {
      throw new Error(`Missing referenced OOXML part: ${normSrc}`);
    }

    const dstPath = this.allocateDestinationPath(deckIdx, normSrc, relType, slideNum);
    if (!isPerSlidePart) {
      this.sharedPartCache.set(cacheKey, dstPath);
    }

    const rawXml = await srcFile.async('string');
    const doc = parseXml(rawXml, normSrc);
    let mustSerialize = applyFontMappings(doc, this.fontMappings);

    if (relType === REL_TYPES.SLIDE_MASTER) {
      const masterId = this.nextMasterId++;
      this.clonedMasters.push({ masterPath: dstPath, masterId });

      for (const layoutIdEl of getElementsByLocalName(doc, 'sldLayoutId')) {
        layoutIdEl.setAttribute('id', String(this.nextLayoutId++));
      }
      mustSerialize = true;
    }

    if (relType === REL_TYPES.NOTES_MASTER) {
      const masterId = this.nextNotesMasterId++;
      this.clonedNotesMasters.push({ masterPath: dstPath, masterId });
    }

    const { outRels, domMutated } = await this.cloneRelationshipsForPart(
      deckId,
      deckIdx,
      srcZip,
      normSrc,
      dstPath,
      doc,
      slideNum,
      relType === REL_TYPES.SLIDE_MASTER,
      ownerSlideOutputPath
    );

    this.outputFiles.set(dstPath, mustSerialize || domMutated ? serializeXml(doc) : rawXml);
    if (outRels.length > 0) {
      this.outputFiles.set(getRelsPathForPart(dstPath), serializeRels(outRels));
    }

    return dstPath;
  }

  private async cloneRelationshipsForPart(
    deckId: string,
    deckIdx: number,
    srcZip: JSZip,
    srcPartPath: string,
    dstPartPath: string,
    ownerDoc: XmlDocument,
    slideNum?: number,
    isInsideMaster = false,
    ownerSlideOutputPath?: string
  ): Promise<{ outRels: OoxmlRelationship[]; domMutated: boolean }> {
    const relsFile = getZipFile(srcZip, getRelsPathForPart(srcPartPath));
    if (!relsFile) return { outRels: [], domMutated: false };

    const srcRels = parseRels(await relsFile.async('string'));
    const outRels: OoxmlRelationship[] = [];
    const removedRelIds = new Set<string>();
    let linkUpgraded = false;
    const isNotesSlidePart = srcPartPath.toLowerCase().includes('notesslides/');

    for (const rel of srcRels) {
      if (rel.targetMode === 'External') {
        if (rel.type === REL_TYPES.IMAGE && /^https?:\/\//i.test(rel.target)) {
          const overrideBytes = this.lookupOverride(deckId, rel.target);
          const embeddedBytes =
            overrideBytes || (await fetchExternalImageBytes(rel.target, this.apiOrigin));

          if (embeddedBytes) {
            const kind = detectImageKind(embeddedBytes);
            const pathHint =
              kind !== 'unknown' && kind !== 'html' ? `external.${kind}` : rel.target;

            const { targetZipPath } = await this.mediaStore.addMedia(pathHint, embeddedBytes, {
              dedupe: this.dedupeMedia,
              webpToPng: this.webpToPng,
            });
            if (upgradeBlipLinkToEmbed(ownerDoc, rel.id)) {
              linkUpgraded = true;
            }
            outRels.push({
              id: rel.id,
              type: rel.type,
              target: makeRelativeTarget(dstPartPath, targetZipPath),
              targetMode: 'Internal',
            });
            this.issues.push({
              severity: 'fixed',
              code: 'BROKEN_REL',
              message: overrideBytes
                ? `Replaced external image (${rel.id}) with healed/uploaded image.`
                : `Downloaded & embedded external image (${rel.id}) locally.`,
              slideNumber: slideNum,
            });
            continue;
          }
        }
        outRels.push({ ...rel });
        continue;
      }

      if (rel.type === REL_TYPES.COMMENTS || rel.type === REL_TYPES.COMMENT_AUTHORS) {
        removedRelIds.add(rel.id);
        this.issues.push({
          severity: 'fixed',
          code: 'ORPHANED_META',
          message: `Stripped comment relationship (${rel.id}) from ${srcPartPath}.`,
          slideNumber: slideNum,
        });
        continue;
      }

      const resolvedTarget = resolveRelTarget(srcPartPath, rel.target);

      if (rel.type === REL_TYPES.SLIDE) {
        if (isNotesSlidePart) {
          if (ownerSlideOutputPath) {
            outRels.push({
              id: rel.id,
              type: rel.type,
              target: makeRelativeTarget(dstPartPath, ownerSlideOutputPath),
              targetMode: 'Internal',
            });
          }
        } else {
          // Internal slide-to-slide jump hyperlink (e.g. ppaction://hlinksldjump)
          outRels.push({ ...rel });
          this.pendingHyperlinks.push({
            slideOutputPath: dstPartPath,
            relId: rel.id,
            sourceDeckId: deckId,
            sourceTargetSlidePath: resolvedTarget,
          });
        }
        continue;
      }

      if (rel.type === REL_TYPES.HYPERLINK) {
        outRels.push({ ...rel });
        this.pendingHyperlinks.push({
          slideOutputPath: dstPartPath,
          relId: rel.id,
          sourceDeckId: deckId,
          sourceTargetSlidePath: resolvedTarget,
        });
        continue;
      }

      const targetFile = getZipFile(srcZip, resolvedTarget);
      if (!targetFile) {
        removedRelIds.add(rel.id);
        this.issues.push({
          severity: 'fixed',
          code: 'BROKEN_REL',
          message: `Stripped broken relationship "${rel.target}" (${rel.id}) in ${srcPartPath}.`,
          slideNumber: slideNum,
        });
        continue;
      }

      if (
        !isInsideMaster &&
        rel.type === REL_TYPES.SLIDE_LAYOUT &&
        this.masterMode === 'unify-first' &&
        this.firstClonedLayoutPath
      ) {
        outRels.push({
          id: rel.id,
          type: rel.type,
          target: makeRelativeTarget(dstPartPath, this.firstClonedLayoutPath),
          targetMode: 'Internal',
        });
        continue;
      }

      if (isBinaryPart(resolvedTarget, rel.type)) {
        const bytes = await targetFile.async('uint8array');
        const dotIdx = resolvedTarget.lastIndexOf('.');
        const ext = dotIdx !== -1 ? resolvedTarget.slice(dotIdx + 1).toLowerCase() : 'bin';

        if (
          rel.type === REL_TYPES.IMAGE ||
          rel.type === REL_TYPES.MEDIA ||
          ['png', 'jpg', 'jpeg', 'gif', 'svg', 'webp', 'emf', 'wmf', 'ico', 'mp4', 'mp3', 'wav', 'm4a'].includes(ext)
        ) {
          const overrideBytes = this.lookupOverride(deckId, resolvedTarget);
          const effectiveBytes = overrideBytes || bytes;
          const effectiveKind = overrideBytes ? detectImageKind(overrideBytes) : 'unknown';
          const effectivePath =
            overrideBytes && effectiveKind !== 'unknown' && effectiveKind !== 'html'
              ? `override.${effectiveKind}`
              : resolvedTarget;

          const { targetZipPath } = await this.mediaStore.addMedia(effectivePath, effectiveBytes, {
            dedupe: this.dedupeMedia,
            webpToPng: this.webpToPng,
          });

          if (overrideBytes) {
            this.issues.push({
              severity: 'fixed',
              code: 'BROKEN_REL',
              message: `Replaced "${resolvedTarget}" with healed/uploaded image.`,
              slideNumber: slideNum,
            });
          }

          outRels.push({
            id: rel.id,
            type: rel.type,
            target: makeRelativeTarget(dstPartPath, targetZipPath),
            targetMode: 'Internal',
          });
        } else {
          const embedPath = `ppt/embeddings/d${deckIdx}_embed${this.partCounter++}.${ext}`;
          this.outputFiles.set(embedPath, bytes);
          outRels.push({
            id: rel.id,
            type: rel.type,
            target: makeRelativeTarget(dstPartPath, embedPath),
            targetMode: 'Internal',
          });
        }
        continue;
      }

      const dstTargetPath = await this.cloneSharedXmlPart(
        deckId,
        deckIdx,
        srcZip,
        resolvedTarget,
        rel.type,
        slideNum,
        ownerSlideOutputPath
      );

      if (rel.type === REL_TYPES.SLIDE_LAYOUT && !this.firstClonedLayoutPath) {
        this.firstClonedLayoutPath = dstTargetPath;
      }

      outRels.push({
        id: rel.id,
        type: rel.type,
        target: makeRelativeTarget(dstPartPath, dstTargetPath),
        targetMode: 'Internal',
      });
    }

    const domMutated = removeDeadRelationshipReferences(ownerDoc, removedRelIds) || linkUpgraded;
    return { outRels, domMutated };
  }

  finalizeHyperlinks(): void {
    const byRelsFile = new Map<string, PendingHyperlink[]>();
    for (const item of this.pendingHyperlinks) {
      const relsPath = getRelsPathForPart(item.slideOutputPath);
      const list = byRelsFile.get(relsPath) || [];
      list.push(item);
      byRelsFile.set(relsPath, list);
    }

    for (const [relsPath, items] of byRelsFile.entries()) {
      const rawRels = this.outputFiles.get(relsPath);
      if (typeof rawRels !== 'string') continue;

      const rels = parseRels(rawRels);
      const filtered: OoxmlRelationship[] = [];

      for (const rel of rels) {
        const pending = items.find((p) => p.relId === rel.id);
        if (!pending) {
          filtered.push(rel);
          continue;
        }

        const mappedTarget = this.sourceSlideToOutputSlide.get(
          `${pending.sourceDeckId}::${pending.sourceTargetSlidePath}`
        );

        if (mappedTarget) {
          filtered.push({
            ...rel,
            target: makeRelativeTarget(pending.slideOutputPath, mappedTarget),
          });
        } else {
          this.issues.push({
            severity: 'fixed',
            code: 'BROKEN_REL',
            message: `Removed internal slide hyperlink to unselected slide "${pending.sourceTargetSlidePath}".`,
          });
        }
      }

      this.outputFiles.set(relsPath, serializeRels(filtered));
    }
  }

  getClonedMasters(): ClonedMasterResult[] {
    return this.clonedMasters;
  }

  getClonedNotesMasters(): ClonedMasterResult[] {
    return this.clonedNotesMasters;
  }

  getOutputFiles(): Map<string, string | Uint8Array> {
    return this.outputFiles;
  }
}
