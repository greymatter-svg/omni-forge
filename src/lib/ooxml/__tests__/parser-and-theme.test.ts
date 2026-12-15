import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { parseDocxBuffer } from "../docx-parser";
import { applyTintShade, bakeThemeIntoSubtree, parseThemeXml } from "../theme-baker";
import { NS, findDescendants, getWAttr, parseXml } from "../xml-utils";

async function buildSampleDocx(): Promise<ArrayBuffer> {
  const zip = new JSZip();

  zip.file(
    "word/theme/theme1.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <a:theme xmlns:a="${NS.A}" name="CustomTheme">
      <a:themeElements>
        <a:clrScheme name="CustomColors">
          <a:dk1><a:srgbClr val="112233"/></a:dk1>
          <a:accent1><a:srgbClr val="2F5496"/></a:accent1>
        </a:clrScheme>
        <a:fontScheme name="CustomFonts">
          <a:majorFont><a:latin typeface="Playfair Display"/></a:majorFont>
          <a:minorFont><a:latin typeface="Inter"/></a:minorFont>
        </a:fontScheme>
      </a:themeElements>
    </a:theme>`,
  );

  zip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:styles xmlns:w="${NS.W}">
      <w:style w:type="paragraph" w:styleId="H1Custom">
        <w:name w:val="Heading 1"/>
        <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
      </w:style>
    </w:styles>`,
  );

  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="${NS.W}" xmlns:r="${NS.R}">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="H1Custom"/></w:pPr>
          <w:r><w:t>Chapter One: Overview</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr><w:t>Intro paragraph text here.</w:t></w:r>
        </w:p>
        <w:tbl>
          <w:tr><w:tc><w:p><w:r><w:t>Cell A</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p>
          <w:pPr>
            <w:sectPr>
              <w:pgSz w:w="12240" w:h="15840"/>
              <w:headerReference w:type="default" r:id="rId7"/>
            </w:sectPr>
          </w:pPr>
        </w:p>
        <w:p>
          <w:pPr><w:pStyle w:val="H1Custom"/></w:pPr>
          <w:r><w:t>Appendix: Wide Data Table</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:t>Landscape appendix content.</w:t></w:r>
        </w:p>
        <w:sectPr>
          <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
        </w:sectPr>
      </w:body>
    </w:document>`,
  );

  return zip.generateAsync({ type: "arraybuffer" });
}

describe("Theme Baker", () => {
  it("computes OOXML tint and shade accurately", () => {
    expect(applyTintShade("000000", "80", null)).toBe("7F7F7F");
    expect(applyTintShade("FFFFFF", null, "80")).toBe("808080");
  });

  it("bakes theme colors and fonts into concrete XML attributes", () => {
    const theme = parseThemeXml(`
      <a:theme xmlns:a="${NS.A}">
        <a:themeElements>
          <a:clrScheme name="Test">
            <a:accent1><a:srgbClr val="2F5496"/></a:accent1>
          </a:clrScheme>
          <a:fontScheme name="Test">
            <a:majorFont><a:latin typeface="Fraunces"/></a:majorFont>
            <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
          </a:fontScheme>
        </a:themeElements>
      </a:theme>
    `);

    const dom = parseXml(`
      <w:rPr xmlns:w="${NS.W}">
        <w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>
        <w:color w:val="000000" w:themeColor="accent1"/>
      </w:rPr>
    `);

    bakeThemeIntoSubtree(dom, theme);
    const rFonts = findDescendants(dom, "rFonts", NS.W)[0];
    const color = findDescendants(dom, "color", NS.W)[0];

    expect(getWAttr(rFonts, "ascii")).toBe("Fraunces");
    expect(getWAttr(rFonts, "asciiTheme")).toBeNull();
    expect(getWAttr(color, "val")).toBe("2F5496");
    expect(getWAttr(color, "themeColor")).toBeNull();
  });
});

describe("Section-Aware DOCX Parser", () => {
  it("splits chapters and preserves per-section Portrait vs Landscape geometry", async () => {
    const buf = await buildSampleDocx();
    const parsed = await parseDocxBuffer(buf, "report.docx", 0);

    expect(parsed.chunks).toHaveLength(2);
    expect(parsed.chunks[0].meta.title).toBe("Chapter One: Overview");
    expect(parsed.chunks[0].meta.tableCount).toBe(1);
    expect(parsed.chunks[0].meta.hasHeader).toBe(true);
    expect(parsed.chunks[0].meta.geometry.orientation).toBe("portrait");
    expect(parsed.chunks[0].meta.geometry.label).toBe("Letter");

    expect(parsed.chunks[1].meta.title).toBe("Appendix: Wide Data Table");
    expect(parsed.chunks[1].meta.hasHeader).toBe(false);
    expect(parsed.chunks[1].meta.geometry.orientation).toBe("landscape");
    expect(parsed.summary.fonts).toContain("Inter");
  });
});
