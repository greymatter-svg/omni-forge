import { NextRequest, NextResponse } from 'next/server';

const USER_AGENT = 'PPTXForge/1.0 (https://github.com/pptx-forge; local-client)';

const NON_PHOTO_PATTERN =
  /\b(woodcut|engraving|etching|lithograph|gravure|manuscript|frontispiece|coat[\s_-]of[\s_-]arms|flag[\s_-]of|map[\s_-]of|world[\s_-]map|location[\s_-]map|diagram|flowchart|chart|graph|logo|icon|emblem|seal|stamp|coin|signature|autograph|newspaper|book[\s_-]page|title[\s_-]page|scan|scanned|sketch|drawing|cartoon|caricature|illustration|watercolor|oil[\s_-]on[\s_-]canvas|painting|poster|brochure|leaflet|document|letter|certificate|sheet[\s_-]music|plate[\s_-]\d+|fig\.?[\s_-]\d+|svg)\b/i;

const STOP_AND_NOISE = new Set([
  'the', 'and', 'for', 'with', 'from', 'across', 'per', 'into', 'over', 'under',
  'about', 'humble', 'slide', 'slides', 'presentation', 'deck', 'overview',
  'heritage', 'genetic', 'genetics', 'scale', 'global', 'modern', 'ancient',
  'native', 'versatile', 'varieties', 'variety', 'species', 'natural', 'wild',
  'history', 'background', 'introduction', 'conclusion', 'summary', 'impact',
  'future', 'trends', 'strategy', 'analysis', 'insights', 'key', 'facts',
  'stats', 'data', 'case', 'study', 'report', 'guide', 'image', 'photo',
  'formations', 'formation', 'verified', 'external', 'link', 'links', 'fixed',
  'stress', 'test', 'demo', 'sample', 'final', 'draft', 'copy', 'merged',
  'speaker', 'part', 'version', 'untitled', 'document', 'file', 'quirks',
]);

type Orientation = 'landscape' | 'portrait' | 'square';

interface Candidate {
  title: string;
  url: string;
  fallbackUrl?: string;
  score: number;
}

interface SearchResultBundle {
  resolvedQuery: string;
  correctedFrom?: string;
  candidates: Candidate[];
}

interface SearchCacheEntry {
  expiresAt: number;
  bundle: SearchResultBundle;
}

interface ByteCacheEntry {
  expiresAt: number;
  bytes: ArrayBuffer;
  contentType: string;
}

interface WikiSearchHit {
  pageid: number;
  title: string;
  snippet?: string;
}

interface WikiImagePage {
  pageid?: number;
  title?: string;
  thumbnail?: { source?: string; width?: number; height?: number };
  original?: { source?: string; width?: number; height?: number };
}

interface OpenverseItem {
  title?: string;
  url?: string;
  thumbnail?: string;
  width?: number | null;
  height?: number | null;
  tags?: Array<{ name?: string }>;
}

interface CommonsPage {
  index?: number;
  title?: string;
  imageinfo?: Array<{
    url?: string;
    thumburl?: string;
    mime?: string;
    width?: number;
    height?: number;
  }>;
}

const searchCache = new Map<string, SearchCacheEntry>();
const byteCache = new Map<string, ByteCacheEntry>();
const CACHE_TTL_MS = 20 * 60 * 1000;

async function fetchWithTimeout(
  url: string,
  init: RequestInit = {},
  timeoutMs = 8000
): Promise<Response> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { ...init, signal: controller.signal });
  } finally {
    clearTimeout(timer);
  }
}

function cleanQuery(raw: string): string {
  return raw
    .replace(/\.(png|jpg|jpeg|webp|gif|svg|pptx)$/i, '')
    .replace(/^(image|picture|photo|slide)\s*\d*$/i, '')
    .replace(/[^\w\s-]/g, ' ')
    .replace(/\b(v\d+|\d+x\d+|\d+)\b/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function toStem(word: string): string {
  const w = word.toLowerCase();
  if (w.length > 5 && w.endsWith('ic')) return w.slice(0, -2); // volcanic -> volcan
  if (w.length > 4 && w.endsWith('ies')) return `${w.slice(0, -3)}y`;
  if (w.length > 4 && w.endsWith('oes')) return w.slice(0, -2);
  if (w.length > 4 && w.endsWith('es')) return w.slice(0, -2);
  if (w.length > 3 && w.endsWith('s')) return w.slice(0, -1);
  return w;
}

function tokenizeConcrete(text: string): string[] {
  return cleanQuery(text)
    .toLowerCase()
    .split(/\s+/)
    .filter((w) => w.length > 2 && !STOP_AND_NOISE.has(w));
}

function orientationBonus(
  width: number | null | undefined,
  height: number | null | undefined,
  orientation: Orientation
): number | null {
  if (!width || !height) return 0;
  if (width < 280 || height < 200) return null;
  const ratio = width / height;
  // Reject extreme banners/strips only
  if (ratio < 0.45 || ratio > 3.2) return null;

  if (orientation === 'landscape') {
    if (ratio >= 1.1 && ratio <= 2.3) return 5;
    if (ratio >= 0.85) return 2;
    return -2;
  }
  if (orientation === 'portrait') {
    if (ratio <= 0.9 && ratio >= 0.45) return 5;
    if (ratio <= 1.15) return 2;
    return -2;
  }
  return ratio >= 0.8 && ratio <= 1.25 ? 5 : 1;
}

function stripHtml(html: string): string {
  return html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
}

function scoreLabel(
  label: string,
  queryStems: string[],
  topicBonusStems: string[],
  requireMatch: boolean
): number {
  const haystack = label.toLowerCase();
  if (NON_PHOTO_PATTERN.test(haystack)) return -1;

  let queryMatches = 0;
  for (const stem of queryStems) {
    if (haystack.includes(stem)) queryMatches++;
  }

  let topicMatches = 0;
  for (const stem of topicBonusStems) {
    if (haystack.includes(stem)) topicMatches++;
  }

  if (requireMatch && queryStems.length > 0 && queryMatches === 0) {
    return -1;
  }

  // Reward matching multiple query terms (e.g. both "volcan" and "basalt")
  const allMatchedBonus =
    queryStems.length > 1 && queryMatches === queryStems.length ? 8 : 0;

  return queryMatches * 5 + allMatchedBonus + topicMatches * 2;
}

async function queryWikipediaSearch(
  term: string
): Promise<{ suggestion?: string; hits: WikiSearchHit[] }> {
  try {
    const url = new URL('https://en.wikipedia.org/w/api.php');
    url.searchParams.set('action', 'query');
    url.searchParams.set('list', 'search');
    url.searchParams.set('srsearch', term);
    url.searchParams.set('srinfo', 'suggestion');
    url.searchParams.set('srlimit', '12');
    url.searchParams.set('format', 'json');

    const res = await fetchWithTimeout(url.toString(), {
      headers: { 'User-Agent': USER_AGENT },
    });
    if (!res.ok) return { hits: [] };

    const data = (await res.json()) as {
      query?: {
        searchinfo?: { suggestion?: string };
        search?: WikiSearchHit[];
      };
    };

    return {
      suggestion: data.query?.searchinfo?.suggestion,
      hits: data.query?.search || [],
    };
  } catch {
    return { hits: [] };
  }
}

async function fetchWikipediaPageImages(
  hits: WikiSearchHit[],
  queryStems: string[],
  topicBonusStems: string[],
  orientation: Orientation
): Promise<Candidate[]> {
  if (hits.length === 0) return [];
  try {
    const pageIds = hits.map((h) => h.pageid).join('|');
    const url = new URL('https://en.wikipedia.org/w/api.php');
    url.searchParams.set('action', 'query');
    url.searchParams.set('pageids', pageIds);
    url.searchParams.set('prop', 'pageimages');
    url.searchParams.set('piprop', 'thumbnail|original');
    url.searchParams.set('pithumbsize', '1000');
    url.searchParams.set('format', 'json');

    const res = await fetchWithTimeout(url.toString(), {
      headers: { 'User-Agent': USER_AGENT },
    });
    if (!res.ok) return [];

    const data = (await res.json()) as {
      query?: { pages?: Record<string, WikiImagePage> };
    };
    const pagesById = data.query?.pages || {};
    const out: Candidate[] = [];

    for (let rank = 0; rank < hits.length; rank++) {
      const hit = hits[rank];
      const page = pagesById[String(hit.pageid)];
      if (!page) continue;

      const thumb = page.thumbnail;
      const orig = page.original;
      const imgUrl = thumb?.source || orig?.source || '';
      if (!imgUrl) continue;

      const lowerUrl = imgUrl.toLowerCase();
      if (!lowerUrl.includes('.jpg') && !lowerUrl.includes('.jpeg')) continue;

      const orientScore = orientationBonus(
        thumb?.width || orig?.width,
        thumb?.height || orig?.height,
        orientation
      );
      if (orientScore === null) continue;

      const fileSlug = decodeURIComponent(imgUrl.split('/').pop() || '');
      const semanticContext = `${hit.title} ${stripHtml(hit.snippet || '')} ${fileSlug}`;

      // Reject non-photo filenames/drawings, score using full semantic article context
      if (NON_PHOTO_PATTERN.test(fileSlug)) continue;
      const relScore = scoreLabel(semanticContext, queryStems, topicBonusStems, false);
      if (relScore < 0) continue;

      const rankBoost = Math.max(1, 8 - rank);
      out.push({
        title: hit.title,
        url: imgUrl,
        score: relScore + orientScore + rankBoost + 4,
      });
    }

    return out;
  } catch {
    return [];
  }
}

async function searchOpenversePhotos(
  term: string,
  queryStems: string[],
  topicBonusStems: string[],
  orientation: Orientation
): Promise<Candidate[]> {
  try {
    const apiUrl = new URL('https://api.openverse.org/v1/images/');
    apiUrl.searchParams.set('q', term);
    apiUrl.searchParams.set('category', 'photograph');
    apiUrl.searchParams.set('extension', 'jpg');
    apiUrl.searchParams.set('mature', 'false');
    apiUrl.searchParams.set('page_size', '20');

    const res = await fetchWithTimeout(apiUrl.toString(), {
      headers: { 'User-Agent': USER_AGENT, Accept: 'application/json' },
    });
    if (!res.ok) return [];

    const data = (await res.json()) as { results?: OpenverseItem[] };
    const out: Candidate[] = [];

    for (const item of data.results || []) {
      const url = item.thumbnail || item.url;
      if (!url) continue;

      const orientScore = orientationBonus(item.width, item.height, orientation);
      if (orientScore === null) continue;

      const tags = (item.tags || []).map((t) => t.name || '').join(' ');
      const label = `${item.title || ''} ${tags}`;
      const relScore = scoreLabel(label, queryStems, topicBonusStems, true);
      if (relScore <= 0) continue;

      out.push({
        title: item.title || term,
        url,
        fallbackUrl: item.url && item.url !== item.thumbnail ? item.url : undefined,
        score: relScore + orientScore,
      });
    }
    return out;
  } catch {
    return [];
  }
}

async function searchCommonsPhotos(
  term: string,
  queryStems: string[],
  topicBonusStems: string[],
  orientation: Orientation
): Promise<Candidate[]> {
  try {
    const apiUrl = new URL('https://commons.wikimedia.org/w/api.php');
    apiUrl.searchParams.set('action', 'query');
    apiUrl.searchParams.set('generator', 'search');
    apiUrl.searchParams.set('gsrsearch', `filetype:bitmap ${term}`);
    apiUrl.searchParams.set('gsrnamespace', '6');
    apiUrl.searchParams.set('gsrlimit', '20');
    apiUrl.searchParams.set('prop', 'imageinfo');
    apiUrl.searchParams.set('iiprop', 'url|mime|size');
    apiUrl.searchParams.set('iiurlwidth', '1000');
    apiUrl.searchParams.set('format', 'json');

    const res = await fetchWithTimeout(apiUrl.toString(), {
      headers: { 'User-Agent': USER_AGENT },
    });
    if (!res.ok) return [];

    const data = (await res.json()) as {
      query?: { pages?: Record<string, CommonsPage> };
    };
    const pages = Object.values(data?.query?.pages || {}).sort(
      (a, b) => (a.index ?? 99) - (b.index ?? 99)
    );

    const out: Candidate[] = [];
    for (const page of pages) {
      const info = page.imageinfo?.[0];
      if (!info || info.mime !== 'image/jpeg') continue;

      const orientScore = orientationBonus(info.width, info.height, orientation);
      if (orientScore === null) continue;

      const title = (page.title || '').replace(/^File:/i, '');
      const url = info.thumburl || info.url || '';
      if (!url) continue;

      const relScore = scoreLabel(title, queryStems, topicBonusStems, true);
      if (relScore <= 0) continue;

      out.push({ title, url, score: relScore + orientScore });
    }
    return out;
  } catch {
    return [];
  }
}

async function getRankedBundle(
  query: string,
  topic: string,
  orientation: Orientation
): Promise<SearchResultBundle> {
  const cacheKey = `${query.toLowerCase()}|${topic.toLowerCase()}|${orientation}`;
  const cached = searchCache.get(cacheKey);
  if (cached && cached.expiresAt > Date.now() && cached.bundle.candidates.length > 0) {
    return cached.bundle;
  }

  // Step 1: Query Wikipedia first so we get native spellcheck + semantic article hits
  let effectiveQuery = query;
  let correctedFrom: string | undefined;
  let wikiSearch = await queryWikipediaSearch(query);

  if (
    wikiSearch.suggestion &&
    wikiSearch.suggestion.toLowerCase() !== query.toLowerCase() &&
    wikiSearch.hits.length < 4
  ) {
    const correctedSearch = await queryWikipediaSearch(wikiSearch.suggestion);
    if (correctedSearch.hits.length > wikiSearch.hits.length) {
      correctedFrom = query;
      effectiveQuery = wikiSearch.suggestion;
      wikiSearch = correctedSearch;
    }
  }

  const queryWords = tokenizeConcrete(effectiveQuery);
  const topicWords = tokenizeConcrete(topic);
  const queryStems = Array.from(new Set(queryWords.map(toStem)));
  const topicBonusStems = Array.from(new Set(topicWords.map(toStem)));

  const collected: Candidate[] = [];
  const seenUrls = new Set<string>();
  const pushUnique = (items: Candidate[]) => {
    for (const item of items) {
      if (seenUrls.has(item.url)) continue;
      seenUrls.add(item.url);
      collected.push(item);
    }
  };

  // Step 2: Fetch primary candidates in parallel (Wikipedia lead photos + Openverse + Commons)
  const [wikiPhotos, openversePrimary, commonsPrimary] = await Promise.all([
    fetchWikipediaPageImages(wikiSearch.hits, queryStems, topicBonusStems, orientation),
    searchOpenversePhotos(effectiveQuery, queryStems, topicBonusStems, orientation),
    searchCommonsPhotos(effectiveQuery, queryStems, topicBonusStems, orientation),
  ]);
  pushUnique(wikiPhotos);
  pushUnique(openversePrimary);
  pushUnique(commonsPrimary);

  // Step 3: If multi-word search yielded fewer than 6 photos, broaden to individual concrete nouns
  if (collected.length < 6 && queryWords.length > 1) {
    // Prioritize head noun (usually last word, e.g. "basalt" in "volcanic basalt") then earlier words
    const fallbackTerms = [
      queryWords[queryWords.length - 1],
      ...queryWords.slice(0, -1),
    ];

    for (const word of fallbackTerms) {
      if (collected.length >= 6) break;
      const wordStems = [toStem(word)];
      const [subWiki, subCommons, subOpenverse] = await Promise.all([
        queryWikipediaSearch(word).then((r) =>
          fetchWikipediaPageImages(r.hits.slice(0, 6), queryStems, wordStems, orientation)
        ),
        searchCommonsPhotos(word, wordStems, queryStems, orientation),
        searchOpenversePhotos(word, wordStems, queryStems, orientation),
      ]);
      // Slightly lower score for single-word fallback so full-phrase matches stay first
      pushUnique(subWiki.map((c) => ({ ...c, score: c.score - 3 })));
      pushUnique(subOpenverse.map((c) => ({ ...c, score: c.score - 3 })));
      pushUnique(subCommons.map((c) => ({ ...c, score: c.score - 4 })));
    }
  }

  const ranked = collected.sort((a, b) => b.score - a.score).slice(0, 6);
  const bundle: SearchResultBundle = {
    resolvedQuery: effectiveQuery,
    correctedFrom,
    candidates: ranked,
  };

  if (ranked.length > 0) {
    searchCache.set(cacheKey, {
      expiresAt: Date.now() + CACHE_TTL_MS,
      bundle,
    });
  }

  return bundle;
}

async function downloadCandidateBytes(
  candidate: Candidate
): Promise<{ bytes: ArrayBuffer; contentType: string } | null> {
  const cached = byteCache.get(candidate.url);
  if (cached && cached.expiresAt > Date.now()) {
    return { bytes: cached.bytes, contentType: cached.contentType };
  }

  const urls = [candidate.url, candidate.fallbackUrl].filter(Boolean) as string[];
  for (const u of urls) {
    try {
      const imgRes = await fetchWithTimeout(u, {
        headers: { 'User-Agent': USER_AGENT },
      });
      if (!imgRes.ok) continue;
      const contentType = imgRes.headers.get('content-type') || 'image/jpeg';
      if (!contentType.startsWith('image/jpeg') && !contentType.startsWith('image/png')) {
        continue;
      }
      const bytes = await imgRes.arrayBuffer();
      if (bytes.byteLength < 6000) continue;

      byteCache.set(candidate.url, {
        expiresAt: Date.now() + CACHE_TTL_MS,
        bytes,
        contentType,
      });
      return { bytes, contentType };
    } catch {
      continue;
    }
  }
  return null;
}

export async function GET(req: NextRequest) {
  const action = req.nextUrl.searchParams.get('action') || 'fetch';
  const rawQuery = req.nextUrl.searchParams.get('q') || '';
  const rawTopic = req.nextUrl.searchParams.get('topic') || '';
  const rawOrientation = req.nextUrl.searchParams.get('orientation') || 'landscape';
  const orientation: Orientation =
    rawOrientation === 'portrait' || rawOrientation === 'square'
      ? rawOrientation
      : 'landscape';

  const query = cleanQuery(rawQuery);
  const topic = cleanQuery(rawTopic);

  if (!query || query.length < 3) {
    return NextResponse.json({ error: 'Query too short' }, { status: 400 });
  }

  try {
    const bundle = await getRankedBundle(query, topic, orientation);
    if (bundle.candidates.length === 0) {
      return NextResponse.json({ error: 'No matching photos found' }, { status: 404 });
    }

    if (action === 'search') {
      return NextResponse.json({
        resolvedQuery: bundle.resolvedQuery,
        correctedFrom: bundle.correctedFrom,
        candidates: bundle.candidates.map((c, idx) => ({
          index: idx,
          title: c.title,
        })),
      });
    }

    const idx = Math.max(0, Number(req.nextUrl.searchParams.get('idx')) || 0);
    const chosen = bundle.candidates[idx % bundle.candidates.length];
    const downloaded = await downloadCandidateBytes(chosen);
    if (!downloaded) {
      return NextResponse.json({ error: 'Failed to download image' }, { status: 502 });
    }

    return new NextResponse(downloaded.bytes, {
      status: 200,
      headers: {
        'Content-Type': downloaded.contentType,
        'Cache-Control': 'private, max-age=600',
      },
    });
  } catch (err) {
    return NextResponse.json(
      { error: err instanceof Error ? err.message : 'Image resolution failed' },
      { status: 500 }
    );
  }
}
