import { describe, expect, it } from "vitest";
import { PDFDocument, PageSizes, StandardFonts, degrees } from "pdf-lib";
import { extractPdfOutlines, writePdfOutlines } from "../outlines";
import { parsePdfBuffer } from "../pdf-parser";
import { mergePdfFiles } from "../pdf-merger";

async function buildSamplePdfA(): Promise<ArrayBuffer> {
  const doc = await PDFDocument.create();
  doc.setAuthor("Sensitive Author A");
  doc.setTitle("Original Secret A");
  const font = await doc.embedFont(StandardFonts.Helvetica);

  const p1 = doc.addPage(PageSizes.Letter);
  p1.drawText("Doc A - Page 1", { x: 50, y: 700, size: 16, font });

  const p2 = doc.addPage([PageSizes.Letter[1], PageSizes.Letter[0]]); // Landscape Letter
  p2.drawText("Doc A - Page 2 (Landscape)", { x: 50, y: 500, size: 16, font });

  const form = doc.getForm();
  const nameField = form.createTextField("FullName");
  nameField.setText("Alice");
  nameField.addToPage(p1, { x: 50, y: 600, width: 200, height: 24 });

  writePdfOutlines(doc, [
    {
      title: "Introduction",
      targetPageIndex: 0,
      children: [{ title: "Landscape Chart", targetPageIndex: 1, children: [] }],
    },
  ]);

  const bytes = await doc.save();
  return bytes.slice().buffer;
}

async function buildSamplePdfB(): Promise<ArrayBuffer> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);

  const p1 = doc.addPage(PageSizes.A4);
  p1.drawText("Doc B - Page 1", { x: 50, y: 760, size: 16, font });

  // Overlapping form field name ("FullName") to test AcroForm collision repair
  const form = doc.getForm();
  const nameField = form.createTextField("FullName");
  nameField.setText("Bob");
  nameField.addToPage(p1, { x: 50, y: 660, width: 200, height: 24 });

  writePdfOutlines(doc, [{ title: "Appendix B", targetPageIndex: 0, children: [] }]);

  const bytes = await doc.save();
  return bytes.slice().buffer;
}

describe("PDF Forge Engine", () => {
  it("parses page geometry, outlines, and form counts accurately", async () => {
    const parsed = await parsePdfBuffer(await buildSamplePdfA(), "reportA.pdf", 0);

    expect(parsed.summary.pageCount).toBe(2);
    expect(parsed.summary.pages[0].sizeLabel).toBe("Letter");
    expect(parsed.summary.pages[0].orientation).toBe("portrait");
    expect(parsed.summary.pages[1].orientation).toBe("landscape");
    expect(parsed.summary.outlineCount).toBe(2);
    expect(parsed.summary.formFieldCount).toBe(1);
  });

  it("reorders pages, reconstructs remapped outlines, namespaces colliding AcroForms, and scrubs metadata", async () => {
    const pdfA = await parsePdfBuffer(await buildSamplePdfA(), "reportA.pdf", 0);
    const pdfB = await parsePdfBuffer(await buildSamplePdfB(), "appendixB.pdf", 1);

    // Put Doc B page 0 FIRST, then Doc A page 1 (rotated 90 deg), then Doc A page 0
    const { bytes, stats } = await mergePdfFiles([pdfA, pdfB], {
      orderedPages: [
        { docId: pdfB.id, pageIndex: 0, extraRotation: 0 },
        { docId: pdfA.id, pageIndex: 1, extraRotation: 90 },
        { docId: pdfA.id, pageIndex: 0, extraRotation: 0 },
      ],
      pageSizePreset: "original",
      formMode: "namespace",
      outlineMode: "preserveWithDocRoots",
      stripMetadata: true,
      outputFilename: "final.pdf",
      clearMemoryAfterExport: false,
    });

    expect(stats.totalPages).toBe(3);
    expect(stats.pagesRotated).toBe(1);
    expect(stats.metadataStripped).toBe(true);
    expect(stats.formFieldsProcessed).toBe(2);
    // 2 doc roots + 1 outline from B + 2 outlines from A = 5
    expect(stats.outlinesWritten).toBe(5);

    const outDoc = await PDFDocument.load(bytes);

    // 1. Metadata scrubbed
    expect(outDoc.getAuthor() ?? "").toBe("");
    expect(outDoc.getTitle() ?? "").toBe("");

    // 2. Rotation applied to merged page index 1
    expect(outDoc.getPage(1).getRotation().angle).toBe(degrees(90).angle);

    // 3. Outlines preserved and mapped to new reordered indices
    const outlines = extractPdfOutlines(outDoc);
    expect(outlines).toHaveLength(2);
    expect(outlines[0].title).toBe("appendixB");
    expect(outlines[0].sourcePageIndex).toBe(0);
    expect(outlines[1].title).toBe("reportA");
    expect(outlines[1].sourcePageIndex).toBe(1); // Doc A's first appearance is page 1
    expect(outlines[1].children[0].title).toBe("Introduction");
    expect(outlines[1].children[0].sourcePageIndex).toBe(2); // Doc A page 0 moved to index 2
    expect(outlines[1].children[0].children[0].title).toBe("Landscape Chart");
    expect(outlines[1].children[0].children[0].sourcePageIndex).toBe(1); // Doc A page 1 moved to index 1

    // 4. Colliding AcroForm fields renamed uniquely
    const fieldNames = outDoc
      .getForm()
      .getFields()
      .map((f) => f.getName())
      .sort();
    expect(fieldNames).toEqual(["d1_FullName", "d2_FullName"]);
  });

  it("normalizes mixed page sizes to uniform A4 and flattens AcroForms cleanly", async () => {
    const pdfA = await parsePdfBuffer(await buildSamplePdfA(), "reportA.pdf", 0);

    const { bytes, stats } = await mergePdfFiles([pdfA], {
      orderedPages: [
        { docId: pdfA.id, pageIndex: 0, extraRotation: 0 },
        { docId: pdfA.id, pageIndex: 1, extraRotation: 0 },
      ],
      pageSizePreset: "a4",
      formMode: "flatten",
      outlineMode: "none",
      stripMetadata: false,
      outputFilename: "normalized.pdf",
      clearMemoryAfterExport: false,
    });

    expect(stats.pagesNormalized).toBe(2);
    const outDoc = await PDFDocument.load(bytes);

    // Page 0: Portrait A4
    const s0 = outDoc.getPage(0).getSize();
    expect(Math.round(s0.width)).toBe(Math.round(PageSizes.A4[0]));
    expect(Math.round(s0.height)).toBe(Math.round(PageSizes.A4[1]));

    // Page 1: Landscape A4
    const s1 = outDoc.getPage(1).getSize();
    expect(Math.round(s1.width)).toBe(Math.round(PageSizes.A4[1]));
    expect(Math.round(s1.height)).toBe(Math.round(PageSizes.A4[0]));

    // Form fields flattened -> 0 interactive fields left
    expect(outDoc.getForm().getFields()).toHaveLength(0);
  });
});