import type { Document as XmlDocument, Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import type { LoadedDocx } from "./docx-parser";
import {
  NS,
  findDescendants,
  getWAttr,
  parseXml,
  serializeXml,
  setWAttr,
} from "./xml-utils";

interface LoadedNoteBank {
  footnotes: Map<string, XmlElement>;
  endnotes: Map<string, XmlElement>;
  comments: Map<string, XmlElement>;
}

export class NotesCollector {
  private readonly banks = new Map<string, LoadedNoteBank>();
  private readonly footnotesDom: XmlDocument;
  private readonly endnotesDom: XmlDocument;
  private readonly commentsDom: XmlDocument;

  private nextFootnoteId = 1;
  private nextEndnoteId = 1;
  private nextCommentId = 0;

  public footnotesMerged = 0;
  public endnotesMerged = 0;
  public commentsMerged = 0;

  constructor() {
    this.footnotesDom = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:footnotes xmlns:w="${NS.W}" xmlns:r="${NS.R}">
        <w:footnote w:type="separator" w:id="-1">
          <w:p><w:r><w:separator/></w:r></w:p>
        </w:footnote>
        <w:footnote w:type="continuationSeparator" w:id="0">
          <w:p><w:r><w:continuationSeparator/></w:r></w:p>
        </w:footnote>
      </w:footnotes>`,
    );

    this.endnotesDom = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:endnotes xmlns:w="${NS.W}" xmlns:r="${NS.R}">
        <w:endnote w:type="separator" w:id="-1">
          <w:p><w:r><w:separator/></w:r></w:p>
        </w:endnote>
        <w:endnote w:type="continuationSeparator" w:id="0">
          <w:p><w:r><w:continuationSeparator/></w:r></w:p>
        </w:endnote>
      </w:endnotes>`,
    );

    this.commentsDom = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:comments xmlns:w="${NS.W}" xmlns:r="${NS.R}"/>`,
    );
  }

  async loadDocNotes(doc: LoadedDocx): Promise<void> {
    const bank: LoadedNoteBank = {
      footnotes: new Map(),
      endnotes: new Map(),
      comments: new Map(),
    };

    const fnRaw = await doc.zip.file("word/footnotes.xml")?.async("string");
    if (fnRaw) {
      const dom = parseXml(fnRaw);
      for (const el of findDescendants(dom, "footnote", NS.W)) {
        const id = getWAttr(el, "id");
        if (id && parseInt(id, 10) > 0) bank.footnotes.set(id, el);
      }
    }

    const enRaw = await doc.zip.file("word/endnotes.xml")?.async("string");
    if (enRaw) {
      const dom = parseXml(enRaw);
      for (const el of findDescendants(dom, "endnote", NS.W)) {
        const id = getWAttr(el, "id");
        if (id && parseInt(id, 10) > 0) bank.endnotes.set(id, el);
      }
    }

    const cmRaw = await doc.zip.file("word/comments.xml")?.async("string");
    if (cmRaw) {
      const dom = parseXml(cmRaw);
      for (const el of findDescendants(dom, "comment", NS.W)) {
        const id = getWAttr(el, "id");
        if (id !== null) bank.comments.set(id, el);
      }
    }

    this.banks.set(doc.id, bank);
  }

  /**
   * Re-indexes any footnote, endnote, or comment references inside a chunk subtree
   * and appends the corresponding definitions to the merged XML parts.
   */
  processChunkSubtree(
    docId: string,
    root: XmlNode,
    transformNoteBody?: (noteEl: XmlElement, ownerDoc: XmlDocument) => void,
  ): void {
    const bank = this.banks.get(docId);
    if (!bank) return;

    // 1. Footnotes
    for (const ref of findDescendants(root, "footnoteReference", NS.W)) {
      const oldId = getWAttr(ref, "id");
      if (!oldId || !bank.footnotes.has(oldId)) continue;

      const newId = String(this.nextFootnoteId++);
      setWAttr(ref, "id", newId);

      const imported = this.footnotesDom.importNode(bank.footnotes.get(oldId)!, true) as XmlElement;
      setWAttr(imported, "id", newId);
      transformNoteBody?.(imported, this.footnotesDom);
      this.footnotesDom.documentElement!.appendChild(imported);
      this.footnotesMerged++;
    }

    // 2. Endnotes
    for (const ref of findDescendants(root, "endnoteReference", NS.W)) {
      const oldId = getWAttr(ref, "id");
      if (!oldId || !bank.endnotes.has(oldId)) continue;

      const newId = String(this.nextEndnoteId++);
      setWAttr(ref, "id", newId);

      const imported = this.endnotesDom.importNode(bank.endnotes.get(oldId)!, true) as XmlElement;
      setWAttr(imported, "id", newId);
      transformNoteBody?.(imported, this.endnotesDom);
      this.endnotesDom.documentElement!.appendChild(imported);
      this.endnotesMerged++;
    }

    // 3. Comments (keep start, end, and reference aligned via per-chunk map)
    const commentIdMap = new Map<string, string>();
    const mapCommentId = (oldId: string): string | null => {
      if (commentIdMap.has(oldId)) return commentIdMap.get(oldId)!;
      if (!bank.comments.has(oldId)) return null;

      const newId = String(this.nextCommentId++);
      commentIdMap.set(oldId, newId);

      const imported = this.commentsDom.importNode(bank.comments.get(oldId)!, true) as XmlElement;
      setWAttr(imported, "id", newId);
      transformNoteBody?.(imported, this.commentsDom);
      this.commentsDom.documentElement!.appendChild(imported);
      this.commentsMerged++;
      return newId;
    };

    for (const tag of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
      for (const el of findDescendants(root, tag, NS.W)) {
        const oldId = getWAttr(el, "id");
        if (oldId === null) continue;
        const newId = mapCommentId(oldId);
        if (newId !== null) setWAttr(el, "id", newId);
      }
    }
  }

  getFootnotesXml(): string | null {
    return this.footnotesMerged > 0 ? serializeXml(this.footnotesDom) : null;
  }

  getEndnotesXml(): string | null {
    return this.endnotesMerged > 0 ? serializeXml(this.endnotesDom) : null;
  }

  getCommentsXml(): string | null {
    return this.commentsMerged > 0 ? serializeXml(this.commentsDom) : null;
  }
}

