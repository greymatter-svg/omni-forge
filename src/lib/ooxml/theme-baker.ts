import type { Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";
import {
  NS,
  findDescendants,
  findFirstChild,
  getWAttr,
  isElement,
  parseXml,
  removeWAttr,
  setWAttr,
} from "./xml-utils";

export interface ResolvedTheme {
  colors: Record<string, string>; // e.g. { accent1: "2F5496", dk1: "000000" }
  majorLatin: string | null;
  minorLatin: string | null;
  majorEA: string | null;
  minorEA: string | null;
  majorCS: string | null;
  minorCS: string | null;
}

const THEME_COLOR_ALIASES: Record<string, string> = {
  dark1: "dk1",
  light1: "lt1",
  dark2: "dk2",
  light2: "lt2",
  text1: "dk1",
  background1: "lt1",
  text2: "dk2",
  background2: "lt2",
  hyperlink: "hlink",
  followedHyperlink: "folHlink",
};

export function parseThemeXml(themeXml: string | null): ResolvedTheme {
  const result: ResolvedTheme = {
    colors: {},
    majorLatin: null,
    minorLatin: null,
    majorEA: null,
    minorEA: null,
    majorCS: null,
    minorCS: null,
  };
  if (!themeXml) return result;

  const doc = parseXml(themeXml);
  const clrScheme = findDescendants(doc, "clrScheme", NS.A)[0];
  if (clrScheme) {
    const children = clrScheme.childNodes;
    for (let i = 0; i < children.length; i++) {
      const slot = children.item(i);
      if (!isElement(slot) || !slot.localName) continue;
      const srgb = findFirstChild(slot, "srgbClr");
      const sys = findFirstChild(slot, "sysClr");
      const hex = srgb?.getAttribute("val") || sys?.getAttribute("lastClr") || sys?.getAttribute("val");
      if (hex && /^[0-9A-Fa-f]{6}$/.test(hex)) {
        result.colors[slot.localName] = hex.toUpperCase();
      }
    }
  }

  const fontScheme = findDescendants(doc, "fontScheme", NS.A)[0];
  if (fontScheme) {
    const major = findFirstChild(fontScheme, "majorFont");
    const minor = findFirstChild(fontScheme, "minorFont");
    result.majorLatin = readTypeface(major, "latin");
    result.majorEA = readTypeface(major, "ea");
    result.majorCS = readTypeface(major, "cs");
    result.minorLatin = readTypeface(minor, "latin");
    result.minorEA = readTypeface(minor, "ea");
    result.minorCS = readTypeface(minor, "cs");
  }

  return result;
}

function readTypeface(parent: XmlElement | null, tag: string): string | null {
  if (!parent) return null;
  const child = findFirstChild(parent, tag);
  const face = child?.getAttribute("typeface")?.trim();
  return face ? face : null;
}

export function applyTintShade(hex: string, tintHex: string | null, shadeHex: string | null): string {
  if (!/^[0-9A-Fa-f]{6}$/.test(hex)) return hex;
  let r = parseInt(hex.slice(0, 2), 16);
  let g = parseInt(hex.slice(2, 4), 16);
  let b = parseInt(hex.slice(4, 6), 16);

  if (tintHex && /^[0-9A-Fa-f]{1,2}$/.test(tintHex)) {
    const factor = parseInt(tintHex, 16) / 255;
    r = Math.round(r * factor + 255 * (1 - factor));
    g = Math.round(g * factor + 255 * (1 - factor));
    b = Math.round(b * factor + 255 * (1 - factor));
  }

  if (shadeHex && /^[0-9A-Fa-f]{1,2}$/.test(shadeHex)) {
    const factor = parseInt(shadeHex, 16) / 255;
    r = Math.round(r * factor);
    g = Math.round(g * factor);
    b = Math.round(b * factor);
  }

  const toHex = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, "0").toUpperCase();
  return `${toHex(r)}${toHex(g)}${toHex(b)}`;
}

function resolveThemeColorKey(theme: ResolvedTheme, key: string): string | null {
  const mapped = THEME_COLOR_ALIASES[key] ?? key;
  return theme.colors[mapped] ?? theme.colors[key] ?? null;
}

function resolveThemeFontKey(theme: ResolvedTheme, key: string): string | null {
  switch (key) {
    case "majorHAnsi":
    case "majorAscii":
      return theme.majorLatin;
    case "minorHAnsi":
    case "minorAscii":
      return theme.minorLatin;
    case "majorEastAsia":
      return theme.majorEA ?? theme.majorLatin;
    case "minorEastAsia":
      return theme.minorEA ?? theme.minorLatin;
    case "majorBidi":
      return theme.majorCS ?? theme.majorLatin;
    case "minorBidi":
      return theme.minorCS ?? theme.minorLatin;
    default:
      return null;
  }
}

/**
 * Mutates an XML subtree in place, replacing theme color and theme font
 * references with concrete RGB hex values and explicit font names.
 */
export function bakeThemeIntoSubtree(root: XmlNode, theme: ResolvedTheme): void {
  // 1. Resolve <w:rFonts w:asciiTheme="..." w:hAnsiTheme="..." .../>
  for (const rFonts of findDescendants(root, "rFonts", NS.W)) {
    const pairs: Array<[string, string]> = [
      ["asciiTheme", "ascii"],
      ["hAnsiTheme", "hAnsi"],
      ["eastAsiaTheme", "eastAsia"],
      ["cstheme", "cs"],
    ];
    for (const [themeAttr, concreteAttr] of pairs) {
      const ref = getWAttr(rFonts, themeAttr);
      if (!ref) continue;
      const resolved = resolveThemeFontKey(theme, ref);
      if (resolved) {
        setWAttr(rFonts, concreteAttr, resolved);
      }
      removeWAttr(rFonts, themeAttr);
    }
  }

  // 2. Resolve <w:color w:themeColor="..." w:themeTint="..." w:themeShade="..."/>
  for (const colorEl of findDescendants(root, "color", NS.W)) {
    bakeColorAttributes(colorEl, theme, "val", "themeColor", "themeTint", "themeShade");
  }

  // 3. Resolve <w:shd w:themeFill="..." w:themeColor="..."/>
  for (const shdEl of findDescendants(root, "shd", NS.W)) {
    bakeColorAttributes(shdEl, theme, "fill", "themeFill", "themeFillTint", "themeFillShade");
    bakeColorAttributes(shdEl, theme, "color", "themeColor", "themeTint", "themeShade");
  }

  // 4. Resolve borders (<w:top>, <w:bottom>, <w:left>, <w:right>, <w:insideH>, <w:insideV>)
  for (const tag of ["top", "bottom", "left", "right", "insideH", "insideV"]) {
    for (const borderEl of findDescendants(root, tag, NS.W)) {
      bakeColorAttributes(borderEl, theme, "color", "themeColor", "themeTint", "themeShade");
    }
  }
}

function bakeColorAttributes(
  el: XmlElement,
  theme: ResolvedTheme,
  targetAttr: string,
  themeAttr: string,
  tintAttr: string,
  shadeAttr: string,
): void {
  const themeKey = getWAttr(el, themeAttr);
  if (!themeKey) return;
  const baseHex = resolveThemeColorKey(theme, themeKey);
  if (baseHex) {
    const finalHex = applyTintShade(baseHex, getWAttr(el, tintAttr), getWAttr(el, shadeAttr));
    setWAttr(el, targetAttr, finalHex);
  }
  removeWAttr(el, themeAttr);
  removeWAttr(el, tintAttr);
  removeWAttr(el, shadeAttr);
}
