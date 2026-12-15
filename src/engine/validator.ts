import JSZip from 'jszip';
import {
  REL_TYPES,
  getElementsByLocalName,
  getZipFile,
  normalizeZipPath,
  parseRels,
  parseXml,
  resolveRelTarget,
} from './ooxml';

export interface ValidationResult {
  valid: boolean;
  errors: string[];
}

export async function validatePptx(buffer: Uint8Array): Promise<ValidationResult> {
  const errors: string[] = [];
  const zip = await JSZip.loadAsync(buffer);

  const requiredParts = [
    '[Content_Types].xml',
    '_rels/.rels',
    'ppt/presentation.xml',
    'ppt/_rels/presentation.xml.rels',
  ];

  for (const req of requiredParts) {
    if (!getZipFile(zip, req)) {
      errors.push(`Missing required OOXML part: ${req}`);
    }
  }

  const defaultExts = new Set<string>();
  const overrideParts = new Set<string>();

  const ctFile = getZipFile(zip, '[Content_Types].xml');
  if (ctFile) {
    try {
      const ctDoc = parseXml(await ctFile.async('string'), '[Content_Types].xml');
      for (const def of getElementsByLocalName(ctDoc, 'Default')) {
        const ext = (def.getAttribute('Extension') || '').toLowerCase();
        if (ext) defaultExts.add(ext);
      }
      for (const ov of getElementsByLocalName(ctDoc, 'Override')) {
        const part = normalizeZipPath(ov.getAttribute('PartName') || '').toLowerCase();
        if (part) overrideParts.add(part);
      }
    } catch (err) {
      errors.push((err as Error).message);
    }
  }

  for (const [entryName, entryObj] of Object.entries(zip.files)) {
    if (entryObj.dir) continue;
    const normPath = normalizeZipPath(entryName);
    const lower = normPath.toLowerCase();

    if (lower !== '[content_types].xml' && !lower.endsWith('.rels')) {
      const dot = lower.lastIndexOf('.');
      const ext = dot !== -1 ? lower.slice(dot + 1) : '';
      if (!overrideParts.has(lower) && !defaultExts.has(ext)) {
        errors.push(`Unregistered part in [Content_Types].xml: ${normPath}`);
      }
    }

    if (lower.endsWith('.rels')) {
      try {
        const rels = parseRels(await entryObj.async('string'));
        const seenIds = new Set<string>();
        const ownerPart = normPath
          .replace(/(^|\/)_rels\//, '$1')
          .replace(/\.rels$/i, '');

        for (const rel of rels) {
          if (seenIds.has(rel.id)) {
            errors.push(`Duplicate relationship ID "${rel.id}" in ${normPath}`);
          }
          seenIds.add(rel.id);

          if (rel.targetMode === 'Internal') {
            const resolved = resolveRelTarget(ownerPart, rel.target);
            if (!getZipFile(zip, resolved)) {
              errors.push(`Dangling relationship target "${rel.target}" -> "${resolved}" in ${normPath}`);
            }
            if (rel.type === REL_TYPES.SLIDE && !resolved.toLowerCase().startsWith('ppt/slides/slide')) {
              errors.push(`Invalid slide relationship target "${resolved}" in ${normPath}`);
            }
          }
        }
      } catch (err) {
        errors.push((err as Error).message);
      }
    } else if (lower.endsWith('.xml')) {
      try {
        parseXml(await entryObj.async('string'), normPath);
      } catch (err) {
        errors.push((err as Error).message);
      }
    }
  }

  const presFile = getZipFile(zip, 'ppt/presentation.xml');
  if (presFile) {
    try {
      const presDoc = parseXml(await presFile.async('string'), 'ppt/presentation.xml');
      const seenSldIds = new Set<string>();
      for (const el of getElementsByLocalName(presDoc, 'sldId')) {
        const id = el.getAttribute('id') || '';
        if (seenSldIds.has(id)) {
          errors.push(`Duplicate sldId "${id}" in ppt/presentation.xml`);
        }
        seenSldIds.add(id);
        if (Number(id) < 256) {
          errors.push(`Invalid sldId "${id}" (< 256) in ppt/presentation.xml`);
        }
      }

      const seenMasterIds = new Set<string>();
      for (const el of getElementsByLocalName(presDoc, 'sldMasterId')) {
        const id = el.getAttribute('id') || '';
        if (seenMasterIds.has(id)) {
          errors.push(`Duplicate sldMasterId "${id}" in ppt/presentation.xml`);
        }
        seenMasterIds.add(id);
      }
    } catch {
      // Already caught above
    }
  }

  return { valid: errors.length === 0, errors };
}
