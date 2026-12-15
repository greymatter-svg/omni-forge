import {
  DOMParser,
  XMLSerializer,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from "@xmldom/xmldom";

export const NS = {
  W: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  R: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  A: "http://schemas.openxmlformats.org/drawingml/2006/main",
  WP: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  PIC: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  REL: "http://schemas.openxmlformats.org/package/2006/relationships",
  CT: "http://schemas.openxmlformats.org/package/2006/content-types",
  XML: "http://www.w3.org/XML/1998/namespace",
} as const;

const parser = new DOMParser();
const serializer = new XMLSerializer();

export function parseXml(xml: string): XmlDocument {
  return parser.parseFromString(xml, "application/xml");
}

export function serializeXml(node: XmlNode): string {
  const raw = serializer.serializeToString(node);
  if (raw.startsWith("<?xml")) return raw;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
}

export function isElement(node: XmlNode | null | undefined): node is XmlElement {
  return Boolean(node && node.nodeType === 1);
}

export function getChildElements(parent: XmlNode, localName?: string): XmlElement[] {
  const out: XmlElement[] = [];
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const child = children.item(i);
    if (!isElement(child)) continue;
    if (!localName || child.localName === localName) {
      out.push(child);
    }
  }
  return out;
}

export function findFirstChild(parent: XmlNode, localName: string): XmlElement | null {
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const child = children.item(i);
    if (isElement(child) && child.localName === localName) {
      return child;
    }
  }
  return null;
}

export function findDescendants(root: XmlNode, localName: string, ns?: string): XmlElement[] {
  const el = root as XmlElement;
  const list = ns
    ? el.getElementsByTagNameNS(ns, localName)
    : el.getElementsByTagName(localName);
  const out: XmlElement[] = [];
  for (let i = 0; i < list.length; i++) {
    const item = list.item(i);
    if (isElement(item)) out.push(item);
  }
  return out;
}

export function getWAttr(el: XmlElement, localName: string): string | null {
  const byNs = el.getAttributeNS(NS.W, localName);
  if (byNs) return byNs;
  const byPrefix = el.getAttribute(`w:${localName}`);
  if (byPrefix) return byPrefix;
  const bare = el.getAttribute(localName);
  return bare || null;
}

export function setWAttr(el: XmlElement, localName: string, value: string): void {
  el.setAttributeNS(NS.W, `w:${localName}`, value);
}

export function removeWAttr(el: XmlElement, localName: string): void {
  el.removeAttributeNS(NS.W, localName);
  el.removeAttribute(`w:${localName}`);
  el.removeAttribute(localName);
}

export function createWElement(doc: XmlDocument, localName: string): XmlElement {
  return doc.createElementNS(NS.W, `w:${localName}`);
}

export function extractText(node: XmlNode): string {
  const parts: string[] = [];
  const walk = (current: XmlNode) => {
    if (!isElement(current)) return;
    if (current.namespaceURI === NS.W) {
      if (current.localName === "t" || current.localName === "instrText") {
        if (current.textContent) parts.push(current.textContent);
        return;
      }
      if (current.localName === "tab" || current.localName === "br" || current.localName === "cr") {
        parts.push(" ");
        return;
      }
    }
    const children = current.childNodes;
    for (let i = 0; i < children.length; i++) {
      const child = children.item(i);
      if (child) walk(child);
    }
    if (current.namespaceURI === NS.W && (current.localName === "p" || current.localName === "tc")) {
      parts.push(" ");
    }
  };
  walk(node);
  return parts.join("").replace(/\s+/g, " ").trim();
}

export function countWords(text: string): number {
  const cleaned = text.trim();
  if (!cleaned) return 0;
  return cleaned.split(/\s+/).length;
}
