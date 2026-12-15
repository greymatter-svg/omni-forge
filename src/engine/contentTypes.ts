import { NS, parseXml, serializeXml } from './ooxml';

const DEFAULT_MIME_BY_EXT: Record<string, string> = {
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
  xml: 'application/xml',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jfif: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  ico: 'image/x-icon',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  mp4: 'video/mp4',
  webm: 'video/webm',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  m4a: 'audio/mp4',
  ogg: 'audio/ogg',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  bin: 'application/vnd.openxmlformats-officedocument.oleObject',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
};

function inferXmlOverrideContentType(partPath: string, xmlContent: string): string | null {
  const lower = partPath.toLowerCase();

  if (lower === 'ppt/presentation.xml') {
    return 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
  }
  if (lower === 'ppt/presprops.xml') {
    return 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml';
  }
  if (lower === 'ppt/viewprops.xml') {
    return 'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml';
  }
  if (lower === 'ppt/tablestyles.xml') {
    return 'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml';
  }
  if (lower.startsWith('ppt/slides/slide') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
  }
  if (lower.startsWith('ppt/slidelayouts/') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml';
  }
  if (lower.startsWith('ppt/slidemasters/') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml';
  }
  if (lower.startsWith('ppt/theme/') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.theme+xml';
  }
  if (lower.startsWith('ppt/notesslides/') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
  }
  if (lower.startsWith('ppt/notesmasters/') && lower.endsWith('.xml')) {
    return 'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml';
  }
  if (lower.startsWith('ppt/charts/') && lower.endsWith('.xml')) {
    if (lower.includes('colors')) return 'application/vnd.ms-office.chartcolorstyle+xml';
    if (lower.includes('style')) return 'application/vnd.ms-office.chartstyle+xml';
    return 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
  }
  if (lower.startsWith('ppt/diagrams/') && lower.endsWith('.xml')) {
    if (xmlContent.includes(':dataModel') || xmlContent.includes('<dataModel')) {
      return 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml';
    }
    if (xmlContent.includes(':layoutDef') || xmlContent.includes('<layoutDef')) {
      return 'application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml';
    }
    if (xmlContent.includes(':colorsDef') || xmlContent.includes('<colorsDef')) {
      return 'application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml';
    }
    if (xmlContent.includes(':styleDef') || xmlContent.includes('<styleDef')) {
      return 'application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml';
    }
    return 'application/vnd.ms-office.drawingml.diagramDrawing+xml';
  }
  if (lower === 'docprops/core.xml') {
    return 'application/vnd.openxmlformats-package.core-properties+xml';
  }
  if (lower === 'docprops/app.xml') {
    return 'application/vnd.openxmlformats-officedocument.extended-properties+xml';
  }

  return null;
}

export function buildContentTypesXml(archiveEntries: Map<string, string | Uint8Array>): string {
  const doc = parseXml(`<Types xmlns="${NS.CONTENT_TYPES}"/>`, '[Content_Types].xml');
  const root = doc.documentElement!;

  const extensions = new Set<string>(['rels', 'xml']);
  const overrides: Array<{ partName: string; contentType: string }> = [];

  for (const [rawPath, content] of archiveEntries.entries()) {
    const path = rawPath.replace(/^\/+/, '');
    if (path === '[Content_Types].xml') continue;

    const dotIdx = path.lastIndexOf('.');
    const ext = dotIdx !== -1 ? path.slice(dotIdx + 1).toLowerCase() : '';
    if (ext && DEFAULT_MIME_BY_EXT[ext]) {
      extensions.add(ext);
    }

    if (ext === 'xml' && typeof content === 'string') {
      const overrideType = inferXmlOverrideContentType(path, content);
      if (overrideType) {
        overrides.push({ partName: `/${path}`, contentType: overrideType });
      }
    }
  }

  for (const ext of Array.from(extensions).sort()) {
    const contentType = DEFAULT_MIME_BY_EXT[ext];
    if (!contentType) continue;
    const el = doc.createElementNS(NS.CONTENT_TYPES, 'Default');
    el.setAttribute('Extension', ext);
    el.setAttribute('ContentType', contentType);
    root.appendChild(el);
  }

  for (const ov of overrides.sort((a, b) => a.partName.localeCompare(b.partName))) {
    const el = doc.createElementNS(NS.CONTENT_TYPES, 'Override');
    el.setAttribute('PartName', ov.partName);
    el.setAttribute('ContentType', ov.contentType);
    root.appendChild(el);
  }

  return serializeXml(doc);
}

