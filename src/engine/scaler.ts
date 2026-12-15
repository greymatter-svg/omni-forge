import { AspectRatioPreset, SlideDimensions } from './types';
import { XmlDocument, XmlElement, getElementsByLocalName } from './ooxml';

export const PRESET_DIMENSIONS: Record<'16:9' | '4:3', SlideDimensions> = {
  '16:9': { cx: 12192000, cy: 6858000, label: '16:9 Widescreen' },
  '4:3': { cx: 9144000, cy: 6858000, label: '4:3 Standard' },
};

export function resolveTargetDimensions(
  preset: AspectRatioPreset,
  firstDeckDims: SlideDimensions
): SlideDimensions {
  if (preset === '16:9') return PRESET_DIMENSIONS['16:9'];
  if (preset === '4:3') return PRESET_DIMENSIONS['4:3'];
  return firstDeckDims;
}

function getDirectChildByLocalName(parent: XmlElement, localName: string): XmlElement | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1) {
      const el = node as XmlElement;
      const name = el.localName || el.nodeName.split(':').pop();
      if (name === localName) return el;
    }
  }
  return null;
}

function scaleTransform(xfrm: XmlElement, scale: number, offsetX: number, offsetY: number): void {
  const off = getDirectChildByLocalName(xfrm, 'off');
  const ext = getDirectChildByLocalName(xfrm, 'ext');

  if (off) {
    const x = Number(off.getAttribute('x'));
    const y = Number(off.getAttribute('y'));
    if (!Number.isNaN(x)) off.setAttribute('x', String(Math.round(x * scale + offsetX)));
    if (!Number.isNaN(y)) off.setAttribute('y', String(Math.round(y * scale + offsetY)));
  }

  if (ext) {
    const cx = Number(ext.getAttribute('cx'));
    const cy = Number(ext.getAttribute('cy'));
    if (!Number.isNaN(cx)) ext.setAttribute('cx', String(Math.round(cx * scale)));
    if (!Number.isNaN(cy)) ext.setAttribute('cy', String(Math.round(cy * scale)));
  }
}

function scaleShapeContainer(container: XmlElement, scale: number, offsetX: number, offsetY: number): void {
  for (let i = 0; i < container.childNodes.length; i++) {
    const node = container.childNodes[i];
    if (node.nodeType !== 1) continue;
    const el = node as XmlElement;
    const tag = el.localName || el.nodeName.split(':').pop();

    if (tag === 'grpSp') {
      const grpSpPr = getDirectChildByLocalName(el, 'grpSpPr');
      const xfrm = grpSpPr ? getDirectChildByLocalName(grpSpPr, 'xfrm') : null;
      if (xfrm) {
        // Scale outer group box; keep chOff/chExt in local group coordinate space
        scaleTransform(xfrm, scale, offsetX, offsetY);
      }
      continue;
    }

    if (['sp', 'pic', 'graphicFrame', 'cxnSp'].includes(tag || '')) {
      const spPr = getDirectChildByLocalName(el, 'spPr');
      const xfrm = spPr
        ? getDirectChildByLocalName(spPr, 'xfrm')
        : getDirectChildByLocalName(el, 'xfrm');
      if (xfrm) {
        scaleTransform(xfrm, scale, offsetX, offsetY);
      }
    }
  }
}

export function scaleSlideDocument(
  slideDoc: XmlDocument,
  srcDims: SlideDimensions,
  dstDims: SlideDimensions
): boolean {
  if (srcDims.cx === dstDims.cx && srcDims.cy === dstDims.cy) {
    return false;
  }

  const scaleX = dstDims.cx / srcDims.cx;
  const scaleY = dstDims.cy / srcDims.cy;
  const scale = Math.min(scaleX, scaleY);
  const offsetX = Math.round((dstDims.cx - srcDims.cx * scale) / 2);
  const offsetY = Math.round((dstDims.cy - srcDims.cy * scale) / 2);

  const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
  if (spTree) {
    scaleShapeContainer(spTree, scale, offsetX, offsetY);
  }

  // Scale table column widths and row heights
  for (const col of getElementsByLocalName(slideDoc, 'gridCol')) {
    const w = Number(col.getAttribute('w'));
    if (!Number.isNaN(w) && w > 0) col.setAttribute('w', String(Math.round(w * scale)));
  }
  for (const tr of getElementsByLocalName(slideDoc, 'tr')) {
    const h = Number(tr.getAttribute('h'));
    if (!Number.isNaN(h) && h > 0) tr.setAttribute('h', String(Math.round(h * scale)));
  }

  // Scale font sizes
  for (const tag of ['rPr', 'defRPr', 'endParaRPr']) {
    for (const el of getElementsByLocalName(slideDoc, tag)) {
      const sz = el.getAttribute('sz');
      if (sz) {
        const numeric = Number(sz);
        if (!Number.isNaN(numeric) && numeric > 0) {
          el.setAttribute('sz', String(Math.max(100, Math.round(numeric * scale))));
        }
      }
    }
  }

  return true;
}
