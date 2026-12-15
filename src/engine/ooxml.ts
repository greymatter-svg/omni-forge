import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';

export type XmlDocument = ReturnType<DOMParser['parseFromString']>;
export type XmlElement = NonNullable<XmlDocument['documentElement']>;

export const NS = {
  REL: 'http://schemas.openxmlformats.org/package/2006/relationships',
  OFFICE_REL: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  PRESENTATION: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  DRAWING: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  CONTENT_TYPES: 'http://schemas.openxmlformats.org/package/2006/content-types',
} as const;

export const REL_TYPES = {
  SLIDE: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
  SLIDE_LAYOUT: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
  SLIDE_MASTER: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster',
  THEME: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  IMAGE: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  MEDIA: 'http://schemas.microsoft.com/office/2007/relationships/media',
  CHART: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  CHART_COLORS: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
  CHART_STYLE: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  PACKAGE: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
  NOTES_SLIDE: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide',
  NOTES_MASTER: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster',
  COMMENTS: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  COMMENT_AUTHORS: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors',
  HYPERLINK: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  DIAGRAM_DATA: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData',
  DIAGRAM_DRAWING: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
  DIAGRAM_LAYOUT: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout',
  DIAGRAM_COLORS: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors',
  DIAGRAM_STYLE: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle',
} as const;

export interface OoxmlRelationship {
  id: string;
  type: string;
  target: string;
  targetMode: 'Internal' | 'External';
}

export function normalizeZipPath(rawPath: string): string {
  const cleaned = rawPath.replace(/\\/g, '/').replace(/^\/+/, '');
  const parts = cleaned.split('/');
  const stack: string[] = [];

  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') {
      stack.pop();
    } else {
      stack.push(part);
    }
  }
  return stack.join('/');
}

export function resolveRelTarget(sourcePartPath: string, target: string): string {
  if (target.startsWith('/')) {
    return normalizeZipPath(target);
  }
  const normalizedSource = normalizeZipPath(sourcePartPath);
  const lastSlash = normalizedSource.lastIndexOf('/');
  const baseDir = lastSlash === -1 ? '' : normalizedSource.slice(0, lastSlash);
  return normalizeZipPath(baseDir ? `${baseDir}/${target}` : target);
}

export function makeRelativeTarget(fromPartPath: string, toPartPath: string): string {
  const fromNorm = normalizeZipPath(fromPartPath);
  const toNorm = normalizeZipPath(toPartPath);

  const fromDirParts = fromNorm.split('/').slice(0, -1);
  const toParts = toNorm.split('/');

  let common = 0;
  while (
    common < fromDirParts.length &&
    common < toParts.length - 1 &&
    fromDirParts[common] === toParts[common]
  ) {
    common++;
  }

  const ups = '../'.repeat(fromDirParts.length - common);
  const rest = toParts.slice(common).join('/');
  return `${ups}${rest}`;
}

export function getRelsPathForPart(partPath: string): string {
  const norm = normalizeZipPath(partPath);
  const lastSlash = norm.lastIndexOf('/');
  if (lastSlash === -1) {
    return `_rels/${norm}.rels`;
  }
  const dir = norm.slice(0, lastSlash);
  const file = norm.slice(lastSlash + 1);
  return `${dir}/_rels/${file}.rels`;
}

export function getZipFile(zip: JSZip, targetPath: string): JSZip.JSZipObject | null {
  const normalized = normalizeZipPath(targetPath);
  const exact = zip.file(normalized);
  if (exact) return exact;

  const lower = normalized.toLowerCase();
  for (const [entryName, entryObj] of Object.entries(zip.files)) {
    if (!entryObj.dir && normalizeZipPath(entryName).toLowerCase() === lower) {
      return entryObj;
    }
  }
  return null;
}

export function parseXml(xmlText: string, contextLabel = 'XML'): XmlDocument {
  let parseError = '';
  const parser = new DOMParser({
    errorHandler: (level: string, msg: string) => {
      if (level === 'error' || level === 'fatalError') {
        parseError = msg;
      }
    },
  });

  const doc = parser.parseFromString(xmlText, 'application/xml');
  if (parseError || !doc || !doc.documentElement) {
    throw new Error(`Malformed ${contextLabel}: ${parseError || 'Missing root element'}`);
  }
  return doc;
}

export function serializeXml(doc: XmlDocument): string {
  const serializer = new XMLSerializer();
  const raw = serializer.serializeToString(doc);
  if (raw.startsWith('<?xml')) {
    return raw;
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
}

export function getElementsByLocalName(root: XmlDocument | XmlElement, localName: string): XmlElement[] {
  const all = root.getElementsByTagName('*');
  const matches: XmlElement[] = [];
  for (let i = 0; i < all.length; i++) {
    const el = all[i] as XmlElement;
    const nodeLocal = el.localName || el.nodeName.split(':').pop();
    if (nodeLocal === localName) {
      matches.push(el);
    }
  }
  return matches;
}

/**
 * Reads namespaced office relationship attributes regardless of prefix (e.g. r:id, ns1:id, ns1:embed).
 */
export function getOfficeRelAttr(el: XmlElement, localName: string): string {
  const direct = el.getAttributeNS(NS.OFFICE_REL, localName) || el.getAttribute(`r:${localName}`);
  if (direct) return direct;

  if (el.attributes) {
    for (let i = 0; i < el.attributes.length; i++) {
      const attr = el.attributes[i];
      if (!attr || !attr.name.includes(':')) continue;
      const attrLocal = attr.localName || attr.name.split(':').pop();
      if (
        attrLocal === localName &&
        (attr.namespaceURI === NS.OFFICE_REL || attr.name.startsWith('ns') || attr.name.startsWith('r:'))
      ) {
        return attr.value || '';
      }
    }
  }
  return '';
}

export function parseRels(relsXmlText: string): OoxmlRelationship[] {
  const doc = parseXml(relsXmlText, 'relationships (.rels)');
  const nodes = getElementsByLocalName(doc, 'Relationship');
  const rels: OoxmlRelationship[] = [];

  for (const el of nodes) {
    const id = el.getAttribute('Id') || '';
    const type = el.getAttribute('Type') || '';
    const target = el.getAttribute('Target') || '';
    const mode = el.getAttribute('TargetMode') === 'External' ? 'External' : 'Internal';
    if (id && type && target) {
      rels.push({ id, type, target, targetMode: mode });
    }
  }
  return rels;
}

export function serializeRels(rels: OoxmlRelationship[]): string {
  const doc = parseXml(`<Relationships xmlns="${NS.REL}"/>`, 'relationships');
  const root = doc.documentElement!;

  for (const rel of rels) {
    const node = doc.createElementNS(NS.REL, 'Relationship');
    node.setAttribute('Id', rel.id);
    node.setAttribute('Type', rel.type);
    node.setAttribute('Target', rel.target);
    if (rel.targetMode === 'External') {
      node.setAttribute('TargetMode', 'External');
    }
    root.appendChild(node);
  }
  return serializeXml(doc);
}
