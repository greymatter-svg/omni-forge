export type SourceTool =
  | 'gamma'
  | 'canva'
  | 'google-slides'
  | 'powerpoint'
  | 'unknown';

export type AspectRatioPreset = '16:9' | '4:3' | 'keep-first';

export type MasterMode = 'preserve-isolated' | 'unify-first';

export interface SlideDimensions {
  cx: number;
  cy: number;
  label: string;
}

export interface DiagnosticIssue {
  severity: 'info' | 'warning' | 'fixed';
  code:
    | 'BROKEN_REL'
    | 'ORPHANED_META'
    | 'WEBP_MEDIA'
    | 'LEADING_SLASH_PATH'
    | 'ASPECT_RATIO_MISMATCH'
    | 'CUSTOM_FONT'
    | 'DEDUPED_MEDIA';
  message: string;
  slideNumber?: number;
}

export interface SlideMediaAsset {
  deckId: string;
  slideIndex: number;
  slideNumber: number;
  mediaPath: string;
  relId: string;
  altText: string;
  suggestedQuery: string;
  byteSize: number;
  width?: number;
  height?: number;
  isLikelyPlaceholder: boolean;
  previewDataUrl?: string;
}

export interface SlideInfo {
  deckId: string;
  slideIndex: number;
  slideNumber: number;
  partPath: string;
  sldId: number;
  title: string;
  fonts: string[];
  hasNotes: boolean;
  hasCharts: boolean;
  hasSmartArt: boolean;
  issues: DiagnosticIssue[];
}

export interface DeckInfo {
  id: string;
  fileName: string;
  sourceTool: SourceTool;
  dimensions: SlideDimensions;
  slides: SlideInfo[];
  fonts: string[];
  mediaAssets: SlideMediaAsset[];
  issues: DiagnosticIssue[];
}

export interface SelectedSlideRef {
  deckId: string;
  slideIndex: number;
}

export interface FontMapping {
  from: string;
  to: string;
}

export interface MergeOptions {
  aspectRatio: AspectRatioPreset;
  masterMode: MasterMode;
  fontMappings: FontMapping[];
  dedupeMedia: boolean;
  apiOrigin?: string;
  mediaOverrides?: Record<string, Uint8Array>;
  webpToPng?: (bytes: Uint8Array) => Promise<Uint8Array>;
}

export interface MergeReport {
  totalSlides: number;
  outputDimensions: SlideDimensions;
  scaledSlidesCount: number;
  dedupedMediaCount: number;
  savedBytes: number;
  transcodedWebpCount: number;
  repairedIssues: DiagnosticIssue[];
  validationErrors: string[];
}
