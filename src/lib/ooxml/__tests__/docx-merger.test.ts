import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { parseDocxBuffer } from "../docx-parser";
import { mergeDocxFiles } from "../docx-merger";
import { NS, findDescendants, getChildElements, getWAttr, parseXml } from "../xml-utils";

const SHARED_PNG_BYTES = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d,
]);

async function createDocA(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file("word/media/logo.png", SHARED_PNG_BYTES);
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0"?><w:hdr xmlns:w="${NS.W}"><w:p><w:r><w:t>CONFIDENTIAL DOC A</w:t></w:r></w:p></w:hdr>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0"?>
    <Relationships xmlns="${NS.REL}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
      <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
    </Relationships>`,
  );
  zip.file(
    "word/styles.xml",
    `<?xml version="1.0"?>
    <w:styles xmlns:w="${NS.W}">
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
    </w:styles>`,
  );
  zip.file(
    "word/numbering.xml",
    `<?xml version="1.0"?>
    <w:numbering xmlns:w="${NS.W}">
      <w:abstractNum w:abstractNumId="0"><w:nsid w:val="11111111"/><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`,
  );
  zip.file(
    "word/footnotes.xml",
    `<?xml version="1.0"?>
    <w:footnotes xmlns:w="${NS.W}">
      <w:footnote w:id="1"><w:p><w:r><w:t>Footnote from Doc A</w:t></w:r></w:p></w:footnote>
    </w:footnotes>`,
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0"?>
    <w:document xmlns:w="${NS.W}" xmlns:r="${NS.R}" xmlns:wp="${NS.WP}" xmlns:a="${NS.A}">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
          <w:bookmarkStart w:id="0" w:name="OrphanOnly"/>
          <w:r><w:t>Doc A Chapter</w:t><w:footnoteReference w:id="1"/></w:r>
        </w:p>
        <w:p>
          <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>
          <w:r>
            <w:drawing><wp:inline><wp:docPr id="1" name="ImgA"/><a:blip r:embed="rId2"/></wp:inline></w:drawing>
          </w:r>
        </w:p>
        <w:sectPr>
          <w:headerReference w:type="default" r:id="rId1"/>
          <w:pgSz w:w="12240" w:h="15840"/>
        </w:sectPr>
      </w:body>
    </w:document>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

async function createDocB(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  // Exact same PNG bytes -> should be SHA-256 deduplicated!
  zip.file("word/media/brand.png", SHARED_PNG_BYTES);
  zip.file(
    "word/theme/theme1.xml",
    `<?xml version="1.0"?>
    <a:theme xmlns:a="${NS.A}">
      <a:themeElements>
        <a:clrScheme name="Crimson"><a:accent1><a:srgbClr val="B91C1C"/></a:accent1></a:clrScheme>
        <a:fontScheme name="Serif"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Times New Roman"/></a:minorFont></a:fontScheme>
      </a:themeElements>
    </a:theme>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0"?>
    <Relationships xmlns="${NS.REL}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/brand.png"/>
    </Relationships>`,
  );
  zip.file(
    "word/styles.xml",
    `<?xml version="1.0"?>
    <w:styles xmlns:w="${NS.W}">
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:name w:val="Heading 1"/>
        <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
        <w:rPr><w:color w:val="000000" w:themeColor="accent1"/></w:rPr>
      </w:style>
    </w:styles>`,
  );
  zip.file(
    "word/numbering.xml",
    `<?xml version="1.0"?>
    <w:numbering xmlns:w="${NS.W}">
      <w:abstractNum w:abstractNumId="0"><w:nsid w:val="22222222"/><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`,
  );
  zip.file(
    "word/footnotes.xml",
    `<?xml version="1.0"?>
    <w:footnotes xmlns:w="${NS.W}">
      <w:footnote w:id="1"><w:p><w:r><w:t>Footnote from Doc B</w:t></w:r></w:p></w:footnote>
    </w:footnotes>`,
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0"?>
    <w:document xmlns:w="${NS.W}" xmlns:r="${NS.R}" xmlns:wp="${NS.WP}" xmlns:a="${NS.A}">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
          <w:r><w:t>Doc B Landscape Chapter</w:t><w:footnoteReference w:id="1"/></w:r>
        </w:p>
        <w:p>
          <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>
          <w:r>
            <w:drawing><wp:inline><wp:docPr id="1" name="ImgB"/><a:blip r:embed="rId1"/></wp:inline></w:drawing>
          </w:r>
        </w:p>
        <w:sectPr>
          <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
        </w:sectPr>
      </w:body>
    </w:document>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

describe("DOCX Merger Engine", () => {
  it("merges two styled docs with theme baking, schema-ordered numbering, SHA-256 dedup, header isolation, and sanitization", async () => {
    const docA = await parseDocxBuffer(await createDocA(), "docA.docx", 0);
    const docB = await parseDocxBuffer(await createDocB(), "docB.docx", 1);

    const { bytes, stats } = await mergeDocxFiles([docA, docB], {
      orderedSectionIds: [docA.chunks[0].meta.id, docB.chunks[0].meta.id],
      styleMode: "keepEach",
      breakMode: "nextPage",
      isolateHeadersFooters: true,
      deduplicateMedia: true,
      transcodeModernImages: true,
      fontMap: {},
      outputFilename: "merged.docx",
      clearMemoryAfterExport: false,
    });

    const outZip = await JSZip.loadAsync(bytes);

    // 1. SHA-256 deduplication saved 1 duplicate PNG
    expect(stats.mediaFilesWritten).toBe(1);
    expect(stats.mediaDuplicatesSaved).toBe(1);

    // 2. Orphaned bookmark removed & wp:docPr IDs globally re-sequenced to 1, 2
    expect(stats.bookmarksRepaired).toBe(1);
    expect(stats.docPrIdsResequenced).toBe(2);
    const docDom = parseXml((await outZip.file("word/document.xml")!.async("string")));
    const docPrIds = findDescendants(docDom, "docPr", NS.WP).map((el) => el.getAttribute("id"));
    expect(docPrIds).toEqual(["1", "2"]);

    // 3. Footnotes re-indexed cleanly to 1 and 2
    expect(stats.footnotesMerged).toBe(2);
    const fnDom = parseXml((await outZip.file("word/footnotes.xml")!.async("string")));
    const fnIds = findDescendants(fnDom, "footnote", NS.W).map((el) => getWAttr(el, "id"));
    expect(fnIds).toEqual(["-1", "0", "1", "2"]);

    // 4. Numbering schema order: all abstractNum BEFORE all num
    const numDom = parseXml((await outZip.file("word/numbering.xml")!.async("string")));
    const numTags = getChildElements(numDom.documentElement!).map((el) => el.localName);
    expect(numTags).toEqual(["abstractNum", "abstractNum", "num", "num"]);

    // 5. Theme baked into Doc B's namespaced Heading1 style (#B91C1C)
    const stylesXml = await outZip.file("word/styles.xml")!.async("string");
    expect(stylesXml).toContain("d2_Heading1");
    expect(stylesXml).toContain("B91C1C");
    expect(stylesXml).toContain("d2_DocBase");

    // 6. Header/Footer inheritance barrier injected for Doc B (which had no header)
    expect(outZip.file("word/header_empty.xml")).not.toBeNull();
    expect(outZip.file("word/footer_empty.xml")).not.toBeNull();

    // 7. Landscape geometry preserved on final section
    const bodyChildren = getChildElements(findDescendants(docDom, "body", NS.W)[0]);
    const finalSectPr = bodyChildren[bodyChildren.length - 1];
    expect(finalSectPr.localName).toBe("sectPr");
    const pgSz = findDescendants(finalSectPr, "pgSz", NS.W)[0];
    expect(getWAttr(pgSz, "orient")).toBe("landscape");
  });

  it("does not inject page breaks between headings of the same document in betweenDocs mode", async () => {
    const zip = new JSZip();
    zip.file(
      "word/styles.xml",
      `<?xml version="1.0"?>
      <w:styles xmlns:w="${NS.W}">
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
      </w:styles>`,
    );
    zip.file(
      "word/document.xml",
      `<?xml version="1.0"?>
      <w:document xmlns:w="${NS.W}" xmlns:r="${NS.R}">
        <w:body>
          <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Section One</w:t></w:r></w:p>
          <w:p><w:r><w:t>First paragraph.</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Section Two</w:t></w:r></w:p>
          <w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Section Three</w:t></w:r></w:p>
          <w:p><w:r><w:t>Third paragraph.</w:t></w:r></w:p>
          <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
        </w:body>
      </w:document>`,
    );

    const parsed = await parseDocxBuffer(await zip.generateAsync({ type: "arraybuffer" }), "single.docx", 0);
    expect(parsed.chunks.length).toBe(3);

    const { bytes } = await mergeDocxFiles([parsed], {
      orderedSectionIds: parsed.chunks.map((c) => c.meta.id),
      styleMode: "keepEach",
      breakMode: "betweenDocs",
      isolateHeadersFooters: true,
      deduplicateMedia: true,
      transcodeModernImages: true,
      fontMap: {},
      outputFilename: "single-out.docx",
      clearMemoryAfterExport: false,
    });

    const outZip = await JSZip.loadAsync(bytes);
    const docDom = parseXml(await outZip.file("word/document.xml")!.async("string"));
    // Only the single trailing body-level <w:sectPr> should exist — zero mid-document section breaks
    const allSectPrs = findDescendants(docDom, "sectPr", NS.W);
    expect(allSectPrs.length).toBe(1);
  });
});